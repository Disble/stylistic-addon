import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import type { DocumentSnapshot } from "../../domain/addressing/DocumentSnapshot.types";
import { ReviewLedger } from "../../domain/review/ReviewLedger";
import type { ReviewLedgerSnapshot } from "../../domain/review/ReviewLedger";
import {
  createOffice,
  createTaskpaneDocument,
  deferred,
  getTaskpaneMocks,
  getTaskpaneReactMocks,
  makeSuggestion,
  resetTaskpaneHarness,
  teardownTaskpaneHarness,
} from "./TaskpaneTestHelper";
import {
  flushTaskpaneWork,
  getRenderedAppProps,
  importTaskpaneRuntime,
} from "./TaskpaneRuntimeTestHelper";

/** Apply result of an analysis that applied one suggestion and left it pending in the document. */
const APPLIED = {
  successCount: 1,
  failedSuggestions: [],
  pendingAfter: {
    pendingStylisticArtifacts: 1,
    hasPendingStylisticArtifacts: true,
    trackChangesActive: true,
  },
  documentState: "pending-review" as const,
  trackChangesActivatedForBatch: false,
  pendingComments: [] as Array<{ suggestionId: string; tag: string; content: string }>,
};

/** The paragraphs the run read; the suggestion `makeSuggestion` builds is addressed against them. */
const RETRIED_SNAPSHOT: DocumentSnapshot = {
  paragraphs: [
    { key: "p0", text: "Contexto con texto original.", indented: false, pendingChanges: false },
  ],
};

/** Builds the ledger snapshot a previous session left in the document. */
function storedSnapshot(
  analysisId: string,
  ids: string[],
  isSelection = false
): ReviewLedgerSnapshot {
  return ReviewLedger.empty()
    .recordAnalysis({
      analysisId,
      isSelection,
      recordedAt: "2026-12-08T09:00:00.000Z",
      suggestions: ids.map((id) => makeSuggestion({ id })),
      failures: [],
    })
    .toSnapshot();
}

/** Lists the `analysis/suggestion:kind` ids of the last ledger snapshot that was saved. */
function lastSavedIds(mocks: ReturnType<typeof getTaskpaneMocks>): string[] {
  const calls = mocks.ledgerSave.mock.calls;
  const snapshot = calls[calls.length - 1][0] as ReviewLedgerSnapshot;
  return snapshot.entries.map(
    (entry) => `${entry.analysisId}/${entry.suggestion.id}:${entry.review.kind}`
  );
}

describe("taskpane review ledger wiring", () => {
  const mocks = getTaskpaneMocks();
  const reactMocks = getTaskpaneReactMocks();

  beforeEach(() => {
    resetTaskpaneHarness();
    vi.spyOn(console, "warn").mockImplementation(() => {});
    vi.spyOn(console, "error").mockImplementation(() => {});
    const officeHarness = createOffice();
    (globalThis as any).document = createTaskpaneDocument();
    (globalThis as any).Office = officeHarness.office;
    (globalThis as any).triggerReady = officeHarness.triggerReady;
  });

  afterEach(() => {
    vi.restoreAllMocks();
    teardownTaskpaneHarness();
  });

  async function openTaskpane() {
    const runtime = await importTaskpaneRuntime();
    (globalThis as any).triggerReady({ host: "Word" });
    await flushTaskpaneWork(40);
    return { ...runtime, appProps: getRenderedAppProps(reactMocks) };
  }

  function emitCompletedAnalysis(analysisId: string, ids: string[], isSelection = false) {
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.completedAnalysisId = analysisId;
      ctx.emitter.emitComplete(
        ids.map((id) => makeSuggestion({ id })),
        { ...APPLIED, successCount: ids.length },
        [],
        isSelection
      );
    });
  }

  it("records a completed analysis with its hub id and shows pending cards of earlier analyses beside the new ones", async () => {
    mocks.ledgerLoad.mockResolvedValue({
      status: "loaded",
      snapshot: storedSnapshot("a1", ["old"]),
    });
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["old"]));
    emitCompletedAnalysis("a2", ["new"]);
    const { appProps, getResultsPanelState } = await openTaskpane();
    expect(getResultsPanelState().visible).toBe(true);

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    expect(lastSavedIds(mocks)).toEqual(["a1/old:pending", "a2/new:pending"]);
    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["old", "new"]);
  });

  it("shows the results before inserting the pending comments, and queues clicks behind that insertion", async () => {
    const events: string[] = [];
    const comments = [
      { suggestionId: "s-1", tag: "stylistic-s-1", content: "[Gramática]\nporque" },
    ];
    let releaseInsert!: () => void;
    mocks.ledgerSave.mockImplementation(async () => {
      events.push("ledger-saved");
    });
    mocks.insertPendingComments.mockImplementationOnce(
      (inserted) =>
        new Promise<void>((resolve) => {
          events.push(
            `insert:${(inserted as typeof comments).map((c) => c.suggestionId).join(",")}`
          );
          releaseInsert = () => {
            events.push("insert-done");
            resolve();
          };
        })
    );
    const certified = mocks.acceptSuggestion.getMockImplementation();
    mocks.acceptSuggestion.mockImplementationOnce((suggestion) => {
      events.push("accept");
      return certified?.(suggestion);
    });
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.completedAnalysisId = "a1";
      ctx.emitter.emitComplete(
        [makeSuggestion({ id: "s-1" })],
        { ...APPLIED, pendingComments: comments },
        [],
        false
      );
    });
    const { appProps, acceptResultsPanelSuggestion, getResultsPanelState } = await openTaskpane();

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["s-1"]);
    expect(events).toEqual(["ledger-saved", "insert:s-1"]);
    expect(mocks.insertPendingComments).toHaveBeenCalledWith(comments);

    const accepting = acceptResultsPanelSuggestion("s-1");
    await flushTaskpaneWork(40);
    expect(events).not.toContain("accept");

    releaseInsert();
    await accepting;
    expect(events.filter((event) => event !== "ledger-saved")).toEqual([
      "insert:s-1",
      "insert-done",
      "accept",
    ]);
  });

  it("still inserts the comments when the review memory cannot be used", async () => {
    const comments = [{ suggestionId: "new", tag: "stylistic-new", content: "c" }];
    mocks.ledgerLoad.mockResolvedValue({ status: "unsupported", schemaVersion: 9 });
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.completedAnalysisId = "a2";
      ctx.emitter.emitComplete(
        [makeSuggestion({ id: "new" })],
        { ...APPLIED, pendingComments: comments },
        [],
        false
      );
    });
    const { appProps, getResultsPanelState } = await openTaskpane();

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["new"]);
    expect(mocks.insertPendingComments).toHaveBeenCalledWith(comments);
    expect(mocks.insertPendingComments).toHaveBeenCalledOnce();
  });

  it("still inserts the comments of applied suggestions when the pipeline fails before showing the results", async () => {
    vi.spyOn(console, "error").mockImplementation(() => {});
    const comments = [{ suggestionId: "s-1", tag: "stylistic-s-1", content: "c" }];
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.result = { ...APPLIED, pendingComments: comments };
      throw new Error("observer failed after apply");
    });
    const { appProps } = await openTaskpane();

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    expect(mocks.insertPendingComments).toHaveBeenCalledWith(comments);
    expect(mocks.insertPendingComments).toHaveBeenCalledOnce();
  });

  it("inserts no Word comments when the user turned them off, and still shows and records the results", async () => {
    const comments = [{ suggestionId: "s-1", tag: "stylistic-s-1", content: "c" }];
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.completedAnalysisId = "a1";
      ctx.emitter.emitComplete(
        [makeSuggestion({ id: "s-1" })],
        { ...APPLIED, pendingComments: comments },
        [],
        false
      );
    });
    const [{ appProps, getResultsPanelState }, { setTaskpaneInsertWordComments }] =
      await Promise.all([openTaskpane(), import("../TaskpaneShellStore")]);
    setTaskpaneInsertWordComments(false);

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["s-1"]);
    expect(lastSavedIds(mocks)).toEqual(["a1/s-1:pending"]);
    expect(mocks.insertPendingComments).not.toHaveBeenCalled();
  });

  it("inserts no Word comments when they are off and the pipeline fails after apply", async () => {
    vi.spyOn(console, "error").mockImplementation(() => {});
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.result = {
        ...APPLIED,
        pendingComments: [{ suggestionId: "s-1", tag: "stylistic-s-1", content: "c" }],
      };
      throw new Error("observer failed after apply");
    });
    const [{ appProps }, { setTaskpaneInsertWordComments }] = await Promise.all([
      openTaskpane(),
      import("../TaskpaneShellStore"),
    ]);
    setTaskpaneInsertWordComments(false);

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    expect(mocks.insertPendingComments).not.toHaveBeenCalled();
  });

  it("logs a failed comment insertion without breaking later clicks", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    mocks.insertPendingComments.mockRejectedValueOnce(new Error("layout exploded"));
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.completedAnalysisId = "a1";
      ctx.emitter.emitComplete(
        [makeSuggestion({ id: "s-1" })],
        { ...APPLIED, pendingComments: [{ suggestionId: "s-1", tag: "t", content: "c" }] },
        [],
        false
      );
    });
    const { appProps, acceptResultsPanelSuggestion } = await openTaskpane();

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);
    await acceptResultsPanelSuggestion("s-1");

    expect(warn).toHaveBeenCalledWith(
      expect.stringContaining("comment insertion failed"),
      expect.any(Error)
    );
    expect(mocks.acceptSuggestion).toHaveBeenCalledOnce();
  });

  it("clears the review memory only after the queued resolutions reached Word", async () => {
    let release!: () => void;
    mocks.acceptSuggestion.mockImplementationOnce(
      () =>
        new Promise<unknown>((resolve) => {
          release = () => resolve(mocks.acceptSuggestion.getMockImplementation()?.());
        })
    );
    emitCompletedAnalysis("a1", ["s-1"]);
    const { appProps, acceptResultsPanelSuggestion } = await openTaskpane();
    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    const accepting = acceptResultsPanelSuggestion("s-1");
    const clearing = appProps.onClearReviewMemory();
    await flushTaskpaneWork(40);
    expect(mocks.ledgerClear).not.toHaveBeenCalled();

    release();
    await accepting;
    await clearing;
    expect(mocks.ledgerClear).toHaveBeenCalledOnce();
  });

  it("refuses to clear the review memory when an analysis queued earlier starts during the wait", async () => {
    vi.spyOn(console, "warn").mockImplementation(() => {});
    let release!: () => void;
    mocks.acceptSuggestion.mockImplementationOnce(
      () =>
        new Promise<unknown>((resolve) => {
          release = () => resolve(mocks.acceptSuggestion.getMockImplementation()?.());
        })
    );
    emitCompletedAnalysis("a1", ["s-1"]);
    const { appProps, acceptResultsPanelSuggestion } = await openTaskpane();
    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    let finishAnalysis!: () => void;
    mocks.run.mockImplementationOnce(
      () =>
        new Promise<void>((resolve) => {
          finishAnalysis = resolve;
        })
    );
    const accepting = acceptResultsPanelSuggestion("s-1");
    const analyzing = appProps.onAnalyze();
    const clearing = appProps.onClearReviewMemory();
    await flushTaskpaneWork(40);
    expect(mocks.run).toHaveBeenCalledOnce();
    release();
    await accepting;

    await expect(clearing).resolves.toBe(false);
    expect(mocks.ledgerClear).not.toHaveBeenCalled();
    finishAnalysis();
    await analyzing;
  });

  it("falls back to the new suggestions only when the stored ledger cannot be used", async () => {
    mocks.ledgerLoad.mockResolvedValue({ status: "unsupported", schemaVersion: 9 });
    emitCompletedAnalysis("a2", ["new"]);
    const { appProps, getResultsPanelState } = await openTaskpane();

    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    expect(mocks.ledgerSave).not.toHaveBeenCalled();
    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["new"]);
    expect(getResultsPanelState().summaryText).toBe(
      "Te faltan 1 de 1 sugerencia aplicada por revisar. Todavía no resolviste ninguna."
    );
  });

  it("records a retried analysis under the analysis id the retry query read", async () => {
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a7";
      ctx.snapshot = RETRIED_SNAPSHOT;
      ctx.emitter.emitAbort("La consulta del análisis falló localmente. Reintentá la consulta.");
    });
    mocks.getAnalysis.mockResolvedValueOnce({
      analysisId: "a7",
      status: "completed",
      chunks: [
        {
          chunkIndex: 0,
          status: "completed",
          suggestions: [makeSuggestion({ id: "r" })],
          dropped: 0,
        },
      ],
    });
    const { appProps, getResultsPanelState } = await openTaskpane();
    await appProps.onAnalyze();
    await flushTaskpaneWork(40);

    await appProps.onRetryAnalysisQuery();
    await flushTaskpaneWork(40);

    expect(lastSavedIds(mocks)).toEqual(["a7/r:pending"]);
    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["r"]);
  });

  it("restores the cards of the stored ledger when the task pane opens, reconciled with Word", async () => {
    mocks.ledgerLoad.mockResolvedValue({
      status: "loaded",
      snapshot: storedSnapshot("a1", ["kept", "gone"], true),
    });
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["kept"]));

    const { getResultsPanelState } = await openTaskpane();

    const state = getResultsPanelState();
    expect(state.visible).toBe(true);
    expect(state.cards.map((card) => `${card.suggestion.id}:${card.cardGroup}`)).toEqual([
      "kept:active",
      "gone:processed",
    ]);
    expect(state.cards[1].resolutionNote).toBe("Resuelta fuera de Stylistic.");
    expect(state.summaryText).toMatch(/^Sobre selección — /);
  });

  function storedWithFailures(): ReviewLedgerSnapshot {
    const failedIds = ["f-1", "f-2"];
    return ReviewLedger.empty()
      .recordAnalysis({
        analysisId: "a1",
        isSelection: false,
        recordedAt: "2026-12-08T09:00:00.000Z",
        suggestions: ["ok", ...failedIds].map((id) => makeSuggestion({ id })),
        failures: failedIds.map((id) => ({
          suggestion: makeSuggestion({ id }),
          reason: "not-found" as const,
          message: "anchor no encontrado",
        })),
      })
      .toSnapshot();
  }

  it("removes a discarded not-applied card from the document memory, and puts it back on undo", async () => {
    mocks.ledgerLoad.mockResolvedValue({ status: "loaded", snapshot: storedWithFailures() });
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["ok"]));
    const { discardResultsPanelSuggestion, getResultsPanelState } = await openTaskpane();
    const savesBefore = mocks.ledgerSave.mock.calls.length;

    discardResultsPanelSuggestion("f-1");
    await flushTaskpaneWork(40);

    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["ok", "f-2"]);
    expect(lastSavedIds(mocks)).toEqual(["a1/ok:pending", "a1/f-2:apply-failed"]);

    getResultsPanelState().toast?.action?.run();
    await flushTaskpaneWork(40);

    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual([
      "ok",
      "f-1",
      "f-2",
    ]);
    expect(lastSavedIds(mocks)).toEqual([
      "a1/ok:pending",
      "a1/f-1:apply-failed",
      "a1/f-2:apply-failed",
    ]);
    expect(mocks.ledgerSave.mock.calls.length - savesBefore).toBe(2);
  });

  it("does not bring discarded cards back when the document is reopened", async () => {
    mocks.ledgerLoad.mockResolvedValue({ status: "loaded", snapshot: storedWithFailures() });
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["ok"]));
    const first = await openTaskpane();

    first.discardResultsPanelFailures();
    await flushTaskpaneWork(40);
    const saved = mocks.ledgerSave.mock.calls[
      mocks.ledgerSave.mock.calls.length - 1
    ][0] as ReviewLedgerSnapshot;
    expect(first.getResultsPanelState().toast?.message).toBe("2 sugerencias descartadas");

    teardownTaskpaneHarness();
    resetTaskpaneHarness();
    const officeHarness = createOffice();
    (globalThis as any).document = createTaskpaneDocument();
    (globalThis as any).Office = officeHarness.office;
    (globalThis as any).triggerReady = officeHarness.triggerReady;
    mocks.ledgerLoad.mockResolvedValue({ status: "loaded", snapshot: saved });
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["ok"]));
    const reopened = await openTaskpane();

    expect(reopened.getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["ok"]);
  });

  it("keeps the panel hidden when there is no ledger to restore", async () => {
    const { getResultsPanelState, getTaskpaneShellState } = await openTaskpane();

    expect(getResultsPanelState().visible).toBe(false);
    expect(getTaskpaneShellState().isRestoringReview).toBe(false);
    expect(mocks.ledgerSave).not.toHaveBeenCalled();
  });

  it("reports the review as restoring until the stored ledger has been read", async () => {
    const load = deferred<unknown>();
    mocks.ledgerLoad.mockReturnValue(load.promise);
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["kept"]));

    const { getResultsPanelState, getTaskpaneShellState } = await openTaskpane();

    expect(getTaskpaneShellState().isRestoringReview).toBe(true);
    expect(getResultsPanelState().visible).toBe(false);

    load.resolve({ status: "loaded", snapshot: storedSnapshot("a1", ["kept"]) });
    await flushTaskpaneWork(40);

    expect(getTaskpaneShellState().isRestoringReview).toBe(false);
    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["kept"]);
  });

  it("stops reporting the review as restoring when the stored ledger cannot be read", async () => {
    mocks.ledgerLoad.mockRejectedValue(new Error("custom XML unavailable"));

    const { getResultsPanelState, getTaskpaneShellState } = await openTaskpane();

    expect(getTaskpaneShellState().isRestoringReview).toBe(false);
    expect(getResultsPanelState().visible).toBe(false);
  });

  it("keeps the panel hidden when the stored ledger is unsupported, without overwriting it", async () => {
    mocks.ledgerLoad.mockResolvedValue({ status: "unsupported", schemaVersion: 9 });

    const { getResultsPanelState } = await openTaskpane();

    expect(getResultsPanelState().visible).toBe(false);
    expect(mocks.ledgerSave).not.toHaveBeenCalled();
  });

  it("records the request and the outcome of an Accept in the ledger", async () => {
    mocks.ledgerLoad.mockResolvedValue({
      status: "loaded",
      snapshot: storedSnapshot("a1", ["p"]),
    });
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["p"]));
    const { getResultsPanelState, acceptResultsPanelSuggestion } = await openTaskpane();

    await acceptResultsPanelSuggestion("p");
    await flushTaskpaneWork(40);

    expect(mocks.acceptSuggestion).toHaveBeenCalledWith(expect.objectContaining({ id: "p" }));
    const saved = mocks.ledgerSave.mock.calls.map(
      (call) => (call[0] as ReviewLedgerSnapshot).entries[0].review.kind
    );
    expect(saved).toEqual(["resolution-requested", "resolved"]);
    expect(getResultsPanelState().cards[0].state).toBe("accepted");
  });
});
