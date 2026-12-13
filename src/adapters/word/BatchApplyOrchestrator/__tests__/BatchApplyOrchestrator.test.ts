import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type {
  AddressedSuggestion,
  DocumentSnapshot,
} from "../../../../domain/addressing/DocumentSnapshot.types";
import type { ApplySuggestionCommandResult } from "../../ApplySuggestionCommand";
import { BatchApplyOrchestrator } from "../BatchApplyOrchestrator";
import { PARAGRAPH_CHANGED_MESSAGE } from "../../location/ParagraphTargetLocator";
import {
  createParagraphHost,
  makeSnapshotParagraph,
  makeTarget,
} from "../../location/ParagraphTargetLocator/__tests__/ParagraphTargetLocatorTestHelper";
import type { FakeParagraphSpec } from "../../location/ParagraphTargetLocator/__tests__/ParagraphTargetLocatorTestHelper";

/** Hoisted mocks standing in for the apply command so the module mock can reach them. */
const hoistedCommandMocks = vi.hoisted(() => ({
  constructor: vi.fn<(target: AddressedSuggestion) => void>(),
  applyAt:
    vi.fn<(target: AddressedSuggestion, range: unknown) => Promise<ApplySuggestionCommandResult>>(),
}));

vi.mock("../../ApplySuggestionCommand", () => ({
  ApplySuggestionCommand: class {
    private readonly target: AddressedSuggestion;

    constructor(target: AddressedSuggestion) {
      this.target = target;
      hoistedCommandMocks.constructor(target);
    }

    applyAt(_context: unknown, range: unknown) {
      return hoistedCommandMocks.applyAt(this.target, range);
    }
  },
}));

/** Review state of a document with nothing pending. */
const IDLE_STATE = {
  pendingStylisticArtifacts: 0,
  hasPendingStylisticArtifacts: false,
  trackChangesActive: true,
};

describe("BatchApplyOrchestrator.run", () => {
  let run: ReturnType<typeof vi.fn>;
  let host: ReturnType<typeof createParagraphHost>;

  beforeEach(() => {
    vi.clearAllMocks();
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
    hoistedCommandMocks.applyAt.mockImplementation(async (target) => ({
      success: true,
      commandId: target.suggestion.id,
    }));
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  /** Installs a fake Word whose `run` hands the callback the given paragraphs. */
  function installWord(specs: FakeParagraphSpec[]): void {
    host = createParagraphHost(specs);
    run = vi.fn(async (callback: (context: Word.RequestContext) => Promise<void>) =>
      callback(host.context)
    );
    vi.stubGlobal("Word", { run });
  }

  /** A snapshot of paragraphs whose raw text is also what Word holds. */
  function setUp(texts: Record<string, string>) {
    installWord(Object.entries(texts).map(([key, text]) => ({ key, text })));
    const snapshot: DocumentSnapshot = {
      paragraphs: Object.entries(texts).map(([key, text]) => makeSnapshotParagraph(key, text)),
    };
    const paragraphs = new Map(snapshot.paragraphs.map((paragraph) => [paragraph.key, paragraph]));
    return {
      snapshot,
      paragraph: (key: string) => {
        const paragraph = paragraphs.get(key);
        if (!paragraph) {
          throw new Error(`No paragraph "${key}" in the snapshot`);
        }
        return paragraph;
      },
    };
  }

  it("applies the targets of a paragraph from its last offset to its first, each at the range it was bound to", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno dos tres" });
    const first = makeTarget("first", paragraph("p1"), "uno");
    const middle = makeTarget("middle", paragraph("p1"), "dos");
    const last = makeTarget("last", paragraph("p1"), "tres");

    await makeOrchestrator().run([middle, last, first], snapshot);

    expect(hoistedCommandMocks.applyAt.mock.calls.map(([target]) => target.suggestion.id)).toEqual([
      "last",
      "middle",
      "first",
    ]);
    expect(hoistedCommandMocks.applyAt.mock.calls.map(([, range]) => range)).toEqual([
      host.hits("p1", "tres")[0],
      host.hits("p1", "dos")[0],
      host.hits("p1", "uno")[0],
    ]);
  });

  it("opens one Word.run per paragraph that has targets and binds all its targets before applying any", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno dos", p2: "tres", p3: "sin cambios" });
    const events: string[] = [];
    hoistedCommandMocks.applyAt.mockImplementation(async (target) => {
      events.push(`apply:${target.suggestion.id}`);
      return { success: true, commandId: target.suggestion.id };
    });
    host.paragraph("p1").search.mockImplementation((text: string) => {
      events.push(`search:${text}`);
      return { items: host.hits("p1", text), load: vi.fn() };
    });

    await makeOrchestrator().run(
      [
        makeTarget("a", paragraph("p1"), "uno"),
        makeTarget("b", paragraph("p1"), "dos"),
        makeTarget("c", paragraph("p2"), "tres"),
      ],
      snapshot
    );

    expect(run).toHaveBeenCalledTimes(2);
    expect(host.document.getParagraphByUniqueLocalId.mock.calls.map(([key]) => key)).toEqual([
      "p1",
      "p2",
    ]);
    expect(events).toEqual(["search:dos", "search:uno", "apply:b", "apply:a", "apply:c"]);
  });

  it("keeps applying the other targets, and reports the failure, when one target fails", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno dos tres" });
    const targets = ["uno", "dos", "tres"].map((text) => makeTarget(text, paragraph("p1"), text));
    hoistedCommandMocks.applyAt.mockImplementation(async (target) =>
      target.suggestion.id === "dos"
        ? { success: false, commandId: "dos", error: "no se pudo aislar" }
        : { success: true, commandId: target.suggestion.id }
    );

    const result = await makeOrchestrator().run(targets, snapshot);

    expect(hoistedCommandMocks.applyAt).toHaveBeenCalledTimes(3);
    expect(result.successCount).toBe(2);
    expect(result.failedSuggestions).toEqual([
      {
        suggestion: targets[1].suggestion,
        reason: "command-error",
        message: "no se pudo aislar",
        // "tres" is later in the paragraph, so it was applied before "dos".
        appliedBefore: ["tres"],
      },
    ]);
  });

  it("reports a generic message when a failed command gives no error text", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno" });
    const target = makeTarget("s1", paragraph("p1"), "uno");
    hoistedCommandMocks.applyAt.mockResolvedValue({ success: false, commandId: "s1" });

    const result = await makeOrchestrator().run([target], snapshot);

    expect(result.failedSuggestions).toEqual([
      {
        suggestion: target.suggestion,
        reason: "command-error",
        message: "Error desconocido al aplicar sugerencia",
      },
    ]);
  });

  it("carries the failure reason a command reports", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno" });
    const target = makeTarget("s1", paragraph("p1"), "uno");
    hoistedCommandMocks.applyAt.mockResolvedValue({
      success: false,
      commandId: "s1",
      error: "Anchor cubierto por un Content Control existente",
      failureReason: "covered-by-existing-cc",
    });

    const result = await makeOrchestrator().run([target], snapshot);

    expect(result.failedSuggestions).toEqual([
      {
        suggestion: target.suggestion,
        reason: "covered-by-existing-cc",
        message: "Anchor cubierto por un Content Control existente",
      },
    ]);
  });

  it("fails a target whose command throws, with the Word error, and still applies the others", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno dos" });
    const targets = ["uno", "dos"].map((text) => makeTarget(text, paragraph("p1"), text));
    hoistedCommandMocks.applyAt.mockImplementation(async (target) => {
      if (target.suggestion.id === "dos") {
        throw new Error("GeneralException: the content control cannot be modified");
      }
      return { success: true, commandId: target.suggestion.id };
    });

    const result = await makeOrchestrator().run(targets, snapshot);

    expect(result.successCount).toBe(1);
    expect(result.failedSuggestions).toEqual([
      {
        suggestion: targets[1].suggestion,
        reason: "command-error",
        message: "GeneralException: the content control cannot be modified",
      },
    ]);
  });

  it("reports the reason of a target that could not be bound and never runs its command", async () => {
    installWord([{ key: "p1", text: "uno dos" }]);
    const snapshotParagraph = makeSnapshotParagraph("p1", "uno tres");
    const target = makeTarget("s1", snapshotParagraph, "tres");

    const result = await makeOrchestrator().run([target], { paragraphs: [snapshotParagraph] });

    expect(hoistedCommandMocks.constructor).not.toHaveBeenCalled();
    expect(result.successCount).toBe(0);
    expect(result.failedSuggestions).toEqual([
      {
        suggestion: target.suggestion,
        reason: "paragraph-changed",
        message: PARAGRAPH_CHANGED_MESSAGE,
      },
    ]);
  });

  it("gives every target without a result the error of a run that fails, and goes on with the next paragraph", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno dos", p2: "tres" });
    const failing = [
      makeTarget("a", paragraph("p1"), "uno"),
      makeTarget("b", paragraph("p1"), "dos"),
    ];
    const healthy = makeTarget("c", paragraph("p2"), "tres");
    host.sync.mockRejectedValueOnce(new Error("Word host disconnected"));

    const result = await makeOrchestrator().run([...failing, healthy], snapshot);

    expect(result.successCount).toBe(1);
    expect(result.failedSuggestions).toEqual(
      [...failing].reverse().map((target) => ({
        suggestion: target.suggestion,
        reason: "command-error",
        message: "Word host disconnected",
      }))
    );
    expect(hoistedCommandMocks.applyAt.mock.calls.map(([target]) => target.suggestion.id)).toEqual([
      "c",
    ]);
  });

  it("keeps the results of the targets already applied when the run fails afterwards", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno dos" });
    const targets = ["uno", "dos"].map((text) => makeTarget(text, paragraph("p1"), text));
    run.mockImplementationOnce(
      async (callback: (context: Word.RequestContext) => Promise<void>) => {
        await callback(host.context);
        throw new Error("Word.run failed on exit");
      }
    );

    const result = await makeOrchestrator().run(targets, snapshot);

    expect(result.successCount).toBe(2);
    expect(result.failedSuggestions).toEqual([]);
  });

  it("lists, on each failure, the suggestions applied before it in the batch, paragraph by paragraph", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno", p2: "dos", p3: "tres" });
    const first = makeTarget("first", paragraph("p1"), "uno");
    const failed = makeTarget("failed", paragraph("p2"), "dos");
    const third = makeTarget("third", paragraph("p3"), "tres");
    hoistedCommandMocks.applyAt.mockImplementation(async (target) =>
      target.suggestion.id === "failed"
        ? { success: false, commandId: "failed", error: "no" }
        : { success: true, commandId: target.suggestion.id }
    );

    const result = await makeOrchestrator().run([first, failed, third], snapshot);

    expect(result.failedSuggestions).toEqual([
      {
        suggestion: failed.suggestion,
        reason: "command-error",
        message: "no",
        appliedBefore: ["first"],
      },
    ]);
  });

  it("returns the pending comments of the applied suggestions without inserting them, after reading the review state", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno", p2: "dos" });
    const events: string[] = [];
    hoistedCommandMocks.applyAt.mockImplementation(async (target) => {
      events.push(`apply:${target.suggestion.id}`);
      const id = target.suggestion.id;
      return id === "bad"
        ? { success: false, commandId: id, error: "no" }
        : {
            success: true,
            commandId: id,
            pendingComment: { suggestionId: id, tag: `t:${id}`, content: "c" },
          };
    });
    const getDocumentReviewState = vi.fn(async () => {
      events.push("review-state");
      return { ...IDLE_STATE, pendingStylisticArtifacts: 1, hasPendingStylisticArtifacts: true };
    });
    const deriveDocumentState = vi.fn().mockReturnValue("pending-review");

    const result = await makeOrchestrator({ getDocumentReviewState, deriveDocumentState }).run(
      [makeTarget("bad", paragraph("p1"), "uno"), makeTarget("good", paragraph("p2"), "dos")],
      snapshot
    );

    expect(events).toEqual(["apply:bad", "apply:good", "review-state"]);
    expect(result.pendingComments).toEqual([{ suggestionId: "good", tag: "t:good", content: "c" }]);
    expect(result.pendingAfter.pendingStylisticArtifacts).toBe(1);
    expect(result.documentState).toBe("pending-review");
    expect(deriveDocumentState).toHaveBeenCalledWith(result.pendingAfter);
  });

  it("reports progress after each suggestion, counting the failed ones", async () => {
    const { snapshot, paragraph } = setUp({ p1: "uno dos", p2: "tres" });
    const onProgress = vi.fn();
    const targets = [
      makeTarget("a", paragraph("p1"), "uno"),
      makeTarget("b", paragraph("p1"), "dos"),
      makeTarget("c", paragraph("p2"), "tres"),
    ];
    hoistedCommandMocks.applyAt.mockImplementation(async (target) =>
      target.suggestion.id === "b"
        ? { success: false, commandId: "b", error: "no" }
        : { success: true, commandId: target.suggestion.id }
    );

    await makeOrchestrator().run(targets, snapshot, onProgress);

    expect(onProgress.mock.calls).toEqual([
      ["applying", 1, 3, "Aplicando sugerencia 1 de 3..."],
      ["applying", 2, 3, "Aplicando sugerencia 2 de 3..."],
      ["applying", 3, 3, "Aplicando sugerencia 3 de 3..."],
    ]);
  });

  describe("marking events", () => {
    it("announces each suggestion just before it is written, in the order they are written, numbered from 1 across paragraphs", async () => {
      const { snapshot, paragraph } = setUp({ p1: "uno dos", p2: "tres" });
      const events: string[] = [];
      hoistedCommandMocks.applyAt.mockImplementation(async (target) => {
        events.push(`apply:${target.suggestion.id}`);
        return { success: true, commandId: target.suggestion.id };
      });
      const onMarking = vi.fn(
        (event: { suggestion: { id: string }; position: number; total: number }) => {
          events.push(`mark:${event.suggestion.id}:${event.position}/${event.total}`);
        }
      );
      const targets = [
        makeTarget("a", paragraph("p1"), "uno"),
        makeTarget("b", paragraph("p1"), "dos"),
        makeTarget("c", paragraph("p2"), "tres"),
      ];

      await makeOrchestrator().run(targets, snapshot, undefined, onMarking);

      expect(events).toEqual([
        "mark:b:1/3",
        "apply:b",
        "mark:a:2/3",
        "apply:a",
        "mark:c:3/3",
        "apply:c",
      ]);
      expect(onMarking.mock.calls[0][0].suggestion).toBe(targets[1].suggestion);
    });

    it("does not announce a target that could not be bound", async () => {
      installWord([{ key: "p1", text: "uno dos" }]);
      const snapshotParagraph = makeSnapshotParagraph("p1", "uno tres");
      const stale = makeTarget("stale", snapshotParagraph, "tres");
      const onMarking = vi.fn();

      await makeOrchestrator().run(
        [stale],
        { paragraphs: [snapshotParagraph] },
        undefined,
        onMarking
      );

      expect(onMarking).not.toHaveBeenCalled();
    });

    it("announces a target whose command then fails, and keeps reporting progress as before", async () => {
      const { snapshot, paragraph } = setUp({ p1: "uno dos" });
      hoistedCommandMocks.applyAt.mockImplementation(async (target) =>
        target.suggestion.id === "b"
          ? { success: false, commandId: "b", error: "no" }
          : { success: true, commandId: target.suggestion.id }
      );
      const onMarking = vi.fn();
      const onProgress = vi.fn();

      await makeOrchestrator().run(
        [makeTarget("a", paragraph("p1"), "uno"), makeTarget("b", paragraph("p1"), "dos")],
        snapshot,
        onProgress,
        onMarking
      );

      expect(onMarking.mock.calls.map(([event]) => event.suggestion.id)).toEqual(["b", "a"]);
      expect(onProgress.mock.calls).toEqual([
        ["applying", 1, 2, "Aplicando sugerencia 1 de 2..."],
        ["applying", 2, 2, "Aplicando sugerencia 2 de 2..."],
      ]);
    });

    it("applies without a marking callback", async () => {
      const { snapshot, paragraph } = setUp({ p1: "uno" });

      const result = await makeOrchestrator().run(
        [makeTarget("a", paragraph("p1"), "uno")],
        snapshot
      );

      expect(result.successCount).toBe(1);
    });
  });

  describe("Track Changes", () => {
    it("is ensured once, before the first paragraph that holds a track-change target, and reported as activated", async () => {
      const { snapshot, paragraph } = setUp({ p1: "uno", p2: "dos", p3: "tres" });
      const events: string[] = [];
      hoistedCommandMocks.applyAt.mockImplementation(async (target) => {
        events.push(`apply:${target.suggestion.id}`);
        return { success: true, commandId: target.suggestion.id };
      });
      const ensureTrackChangesActive = vi.fn(async () => {
        events.push("ensure");
        return true;
      });
      const commentOnly = makeTarget("comment", paragraph("p1"), "uno", {
        suggestion: { type: "comment-only", suggestedText: undefined },
      });

      const result = await makeOrchestrator({ ensureTrackChangesActive }).run(
        [
          commentOnly,
          makeTarget("track-a", paragraph("p2"), "dos"),
          makeTarget("track-b", paragraph("p3"), "tres"),
        ],
        snapshot
      );

      expect(ensureTrackChangesActive).toHaveBeenCalledOnce();
      expect(events).toEqual(["apply:comment", "ensure", "apply:track-a", "apply:track-b"]);
      expect(result.trackChangesActivatedForBatch).toBe(true);
    });

    it("is not ensured when the batch holds only comment-only targets", async () => {
      const { snapshot, paragraph } = setUp({ p1: "uno" });
      const ensureTrackChangesActive = vi.fn().mockResolvedValue(true);
      const commentOnly = makeTarget("comment", paragraph("p1"), "uno", {
        suggestion: { type: "comment-only", suggestedText: undefined },
      });

      const result = await makeOrchestrator({ ensureTrackChangesActive }).run(
        [commentOnly],
        snapshot
      );

      expect(ensureTrackChangesActive).not.toHaveBeenCalled();
      expect(result.trackChangesActivatedForBatch).toBe(false);
    });

    it("is reported as not activated when it was already on", async () => {
      const { snapshot, paragraph } = setUp({ p1: "uno" });
      const ensureTrackChangesActive = vi.fn().mockResolvedValue(false);

      const result = await makeOrchestrator({ ensureTrackChangesActive }).run(
        [makeTarget("s1", paragraph("p1"), "uno")],
        snapshot
      );

      expect(ensureTrackChangesActive).toHaveBeenCalledOnce();
      expect(result.trackChangesActivatedForBatch).toBe(false);
    });
  });

  it("returns the empty aggregate without opening Word when there is nothing to apply", async () => {
    const { snapshot } = setUp({ p1: "uno" });
    const ensureTrackChangesActive = vi.fn();

    const result = await makeOrchestrator({ ensureTrackChangesActive }).run([], snapshot);

    expect(result).toEqual({
      successCount: 0,
      failedSuggestions: [],
      pendingAfter: IDLE_STATE,
      documentState: "idle",
      trackChangesActivatedForBatch: false,
      pendingComments: [],
    });
    expect(run).not.toHaveBeenCalled();
    expect(ensureTrackChangesActive).not.toHaveBeenCalled();
  });

  it("refuses a target addressed to a paragraph its snapshot does not hold", async () => {
    const { snapshot } = setUp({ p1: "uno" });
    const stranger = makeTarget("s1", makeSnapshotParagraph("p9", "otro"), "otro");

    await expect(makeOrchestrator().run([stranger], snapshot)).rejects.toThrow(
      'Suggestion "s1" is addressed to a paragraph outside its snapshot.'
    );

    expect(run).not.toHaveBeenCalled();
  });
});

/** Builds an orchestrator wired to fake dependencies for one test. */
function makeOrchestrator(
  overrides: Partial<ConstructorParameters<typeof BatchApplyOrchestrator>[0]> = {}
): BatchApplyOrchestrator {
  return new BatchApplyOrchestrator({
    ensureTrackChangesActive: vi.fn().mockResolvedValue(false),
    getDocumentReviewState: vi.fn().mockResolvedValue(IDLE_STATE),
    deriveDocumentState: vi.fn().mockReturnValue("idle"),
    ...overrides,
  });
}
