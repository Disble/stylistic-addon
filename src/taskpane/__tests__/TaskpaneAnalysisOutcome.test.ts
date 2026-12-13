import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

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

/** Notice the panel shows when a new review replaces settled cards. */
const NEW_REVIEW_NOTICE =
  "Empezó una revisión nueva. La anterior se cerró y su historial ya no se guarda.";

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

/** A stored review: "open" waits for the author; the others are settled. */
function storedReview(settled: "resolved" | "failed" | "none"): ReviewLedgerSnapshot {
  const suggestions = [makeSuggestion({ id: "open" })];
  const failures = [];
  if (settled !== "none") {
    suggestions.push(makeSuggestion({ id: "settled" }));
  }
  if (settled === "failed") {
    failures.push({
      suggestion: suggestions[1],
      reason: "not-found" as const,
      message: "no encontrado",
    });
  }
  let ledger = ReviewLedger.empty().recordAnalysis({
    analysisId: "a1",
    isSelection: false,
    recordedAt: "2026-12-08T09:00:00.000Z",
    suggestions,
    failures,
  });
  if (settled === "resolved") {
    ledger = ledger.recordResolution({
      suggestionId: "settled",
      action: "accept",
      result: { status: "accepted" },
    });
  }
  return ledger.toSnapshot();
}

describe("taskpane analysis outcome", () => {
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

  async function openTaskpane(stored?: ReviewLedgerSnapshot) {
    if (stored) {
      mocks.ledgerLoad.mockResolvedValue({ status: "loaded", snapshot: stored });
      mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["open"]));
    }
    const runtime = await importTaskpaneRuntime();
    (globalThis as any).triggerReady({ host: "Word" });
    await flushTaskpaneWork(40);
    return { ...runtime, appProps: getRenderedAppProps(reactMocks) };
  }

  function emitCompletedAnalysis(ids: string[]) {
    mocks.run.mockImplementationOnce(async (ctx) => {
      ctx.completedAnalysisId = "a2";
      ctx.emitter.emitComplete(
        ids.map((id) => makeSuggestion({ id })),
        { ...APPLIED, successCount: ids.length },
        [],
        false
      );
    });
  }

  describe("the new review notice", () => {
    it("tells the author when the new analysis replaced settled cards", async () => {
      emitCompletedAnalysis(["new"]);
      const { appProps, getResultsPanelState } = await openTaskpane(storedReview("resolved"));

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      const state = getResultsPanelState();
      expect(state.cards.map((card) => card.suggestion.id)).toEqual(["open", "new"]);
      expect(state.visible).toBe(true);
      expect(state.toast?.message).toBe(NEW_REVIEW_NOTICE);
      expect(state.toast?.action).toBeUndefined();
    });

    it("also tells the author when only not-applied cards were replaced", async () => {
      emitCompletedAnalysis(["new"]);
      const { appProps, getResultsPanelState } = await openTaskpane(storedReview("failed"));

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().toast?.message).toBe(NEW_REVIEW_NOTICE);
    });

    it("says nothing on a first analysis", async () => {
      emitCompletedAnalysis(["new"]);
      const { appProps, getResultsPanelState } = await openTaskpane();

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["new"]);
      expect(getResultsPanelState().toast).toBeUndefined();
    });

    it("says nothing when no settled card was dropped", async () => {
      emitCompletedAnalysis(["new"]);
      const { appProps, getResultsPanelState } = await openTaskpane(storedReview("none"));

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual([
        "open",
        "new",
      ]);
      expect(getResultsPanelState().toast).toBeUndefined();
    });
  });

  describe("the summary strip", () => {
    it("says how many changes were marked and that the profile is still updating", async () => {
      mocks.run.mockImplementationOnce(async (ctx) => {
        ctx.completedAnalysisId = "a2";
        ctx.emitter.emitAnalysisProgress({ progress: null, profile: "pending" });
        ctx.emitter.emitComplete(
          [makeSuggestion({ id: "x" }), makeSuggestion({ id: "y" })],
          { ...APPLIED, successCount: 2 },
          [],
          false
        );
      });
      const { appProps, getResultsPanelState } = await openTaskpane();

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().strip).toMatchObject({
        markedCount: 2,
        profile: "pending",
        isFolding: false,
      });
    });

    it("leaves the profile out when the hub does not report it", async () => {
      emitCompletedAnalysis(["new"]);
      const { appProps, getResultsPanelState } = await openTaskpane();

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().strip).toMatchObject({ markedCount: 1, profile: undefined });
    });

    it("shows no strip when nothing was marked in the document", async () => {
      mocks.run.mockImplementationOnce(async (ctx) => {
        ctx.completedAnalysisId = "a2";
        ctx.emitter.emitComplete(
          [makeSuggestion({ id: "x" })],
          { ...APPLIED, successCount: 0 },
          [],
          false
        );
      });
      const { appProps, getResultsPanelState } = await openTaskpane();

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().strip).toBeUndefined();
    });
  });

  describe("an analysis that ends without results", () => {
    it("brings the earlier cards back when the author cancels it", async () => {
      const running = deferred<void>();
      mocks.run.mockImplementationOnce(async (ctx) => {
        ctx.activeAnalysisId = "a2";
        ctx.emitter.emitProgress(0, 1, "Analizando 1 fragmento(s)...");
        await running.promise;
      });
      const { appProps, getResultsPanelState } = await openTaskpane(storedReview("resolved"));
      const analysis = appProps.onAnalyze();
      await flushTaskpaneWork();
      expect(getResultsPanelState().visible).toBe(false);

      await appProps.onCancelAnalysis();
      running.resolve();
      await analysis;

      expect(getResultsPanelState().visible).toBe(true);
      expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual([
        "open",
        "settled",
      ]);
    });

    it("brings the earlier cards back when the pipeline aborts without a retry", async () => {
      mocks.run.mockImplementationOnce(async (ctx) => {
        ctx.emitter.emitAbort("Choose a provider and a model in the hub.");
      });
      const { appProps, getResultsPanelState } = await openTaskpane(storedReview("resolved"));

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().visible).toBe(true);
      expect(getResultsPanelState().cards).toHaveLength(2);
    });

    it("brings the earlier cards back when the analysis throws", async () => {
      mocks.run.mockRejectedValueOnce(new Error("boom"));
      const { appProps, getResultsPanelState } = await openTaskpane(storedReview("resolved"));

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().visible).toBe(true);
      expect(getResultsPanelState().cards).toHaveLength(2);
    });

    it("keeps them hidden behind the retry screen while a query retry is offered", async () => {
      mocks.run.mockImplementationOnce(async (ctx) => {
        ctx.retryableAnalysisId = "a7";
        ctx.emitter.emitAbort("La consulta del análisis falló localmente. Reintentá la consulta.");
      });
      const { appProps, getResultsPanelState, getTaskpaneShellState } = await openTaskpane(
        storedReview("resolved")
      );

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getTaskpaneShellState().analysisError.retryKind).toBe("retry-query");
      expect(getResultsPanelState().visible).toBe(false);
    });

    it("replaces them with the new results when the analysis succeeds", async () => {
      emitCompletedAnalysis(["new"]);
      const { appProps, getResultsPanelState } = await openTaskpane(storedReview("resolved"));

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual([
        "open",
        "new",
      ]);
    });
  });
});
