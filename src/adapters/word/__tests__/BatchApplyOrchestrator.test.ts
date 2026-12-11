import { beforeEach, describe, expect, it, vi } from "vitest";
import type { CommandResult } from "../../../domain/DocumentApplication.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import { BatchApplyOrchestrator } from "../BatchApplyOrchestrator";

const hoistedCommandMocks = vi.hoisted(() => ({
  constructor: vi.fn<(suggestion: Suggestion) => void>(),
  execute: vi.fn<(suggestion: Suggestion) => Promise<CommandResult>>(),
}));

vi.mock("../ApplySuggestionCommand", () => ({
  ApplySuggestionCommand: class {
    private readonly suggestion: Suggestion;

    constructor(suggestion: Suggestion) {
      this.suggestion = suggestion;
      hoistedCommandMocks.constructor(suggestion);
    }

    execute() {
      return hoistedCommandMocks.execute(this.suggestion);
    }
  },
}));

describe("BatchApplyOrchestrator", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    hoistedCommandMocks.execute.mockResolvedValue({
      success: true,
      commandId: "ok",
    });
  });

  it("returns the pending comments in apply order without inserting them, after reading the review state", async () => {
    const events: string[] = [];
    const getDocumentReviewState = vi.fn(async () => {
      events.push("review-state");
      return {
        pendingStylisticArtifacts: 2,
        hasPendingStylisticArtifacts: true,
        trackChangesActive: true,
      };
    });
    hoistedCommandMocks.execute.mockImplementation(async (suggestion) => {
      events.push(`apply:${suggestion.id}`);
      return {
        success: true,
        commandId: suggestion.id,
        pendingComment: { suggestionId: suggestion.id, tag: `t:${suggestion.id}`, content: "c" },
      } as CommandResult;
    });
    const orchestrator = makeOrchestrator({ getDocumentReviewState });

    const result = await orchestrator.run([makeSuggestion("s-early"), makeSuggestion("s-late")]);

    expect(events).toEqual(["apply:s-late", "apply:s-early", "review-state"]);
    expect(result.pendingComments).toEqual([
      { suggestionId: "s-late", tag: "t:s-late", content: "c" },
      { suggestionId: "s-early", tag: "t:s-early", content: "c" },
    ]);
    expect(result.successCount).toBe(2);
    expect(result.pendingAfter.pendingStylisticArtifacts).toBe(2);
  });

  it("returns no pending comment for failed or not-found suggestions", async () => {
    hoistedCommandMocks.execute
      .mockResolvedValueOnce({
        success: false,
        commandId: "s-late",
        error: "Anchor no encontrado en el contexto",
        locateFailure: { stage: "context" },
      })
      .mockResolvedValueOnce({
        success: true,
        commandId: "s-early",
        pendingComment: { suggestionId: "s-early", tag: "t", content: "c" },
      } as CommandResult);
    const orchestrator = makeOrchestrator();

    const result = await orchestrator.run([makeSuggestion("s-early"), makeSuggestion("s-late")]);

    expect(result.pendingComments).toEqual([{ suggestionId: "s-early", tag: "t", content: "c" }]);
    expect(result.failedSuggestions).toHaveLength(1);
  });

  it("returns an empty comment list when nothing was applied", async () => {
    hoistedCommandMocks.execute.mockResolvedValue({ success: false, commandId: "x", error: "no" });
    const orchestrator = makeOrchestrator();

    const result = await orchestrator.run([makeSuggestion("s-1")]);

    expect(result.pendingComments).toEqual([]);
  });

  it("applies suggestions from the document's last context to its first", async () => {
    const documentText =
      "Tardó mucho en darse cuenta de que el café, y el sabor amargo, no le gustaban.\rFin.";
    const orchestrator = makeOrchestrator({
      readDocumentText: vi.fn().mockResolvedValue(documentText),
    });
    const spanning = makeSuggestionAt(
      "s-spanning",
      "en darse cuenta",
      "Tardó mucho en darse cuenta de que el café, y el sabor amargo, no le gustaban."
    );
    const inner = makeSuggestionAt("s-inner", ", y el sabor", "el café, y el sabor amargo");
    const last = makeSuggestionAt("s-last", "Fin", "Fin.");
    const missing = makeSuggestionAt("s-missing", "nada", "no está en el documento");

    await orchestrator.run([spanning, last, inner, missing]);

    expect(hoistedCommandMocks.constructor.mock.calls.map(([suggestion]) => suggestion.id)).toEqual(
      ["s-last", "s-spanning", "s-inner", "s-missing"]
    );
  });

  it("does not read the document text to order a single suggestion", async () => {
    const readDocumentText = vi.fn().mockResolvedValue("context-s-1");
    const orchestrator = makeOrchestrator({ readDocumentText });

    await orchestrator.run([makeSuggestion("s-1")]);

    expect(readDocumentText).not.toHaveBeenCalled();
    expect(hoistedCommandMocks.constructor).toHaveBeenCalledTimes(1);
  });

  it("applies suggestions in reverse order when the document text is unavailable", async () => {
    const orchestrator = makeOrchestrator({
      readDocumentText: vi.fn().mockRejectedValue(new Error("Word unavailable")),
    });
    const first = makeSuggestionAt("s-first", "a", "a b");
    const second = makeSuggestionAt("s-second", "c", "c d");

    await orchestrator.run([first, second]);

    expect(hoistedCommandMocks.constructor.mock.calls.map(([suggestion]) => suggestion.id)).toEqual(
      ["s-second", "s-first"]
    );
  });

  it("activates Track Changes only once for the first track-change suggestion", async () => {
    const ensureTrackChangesActive = vi.fn().mockResolvedValue(true);
    const orchestrator = makeOrchestrator({ ensureTrackChangesActive });
    const commentOnly = makeSuggestion("s-comment", "comment-only");
    const trackA = makeSuggestion("s-track-a");
    const trackB = makeSuggestion("s-track-b");

    const result = await orchestrator.run([commentOnly, trackA, trackB]);

    expect(ensureTrackChangesActive).toHaveBeenCalledTimes(1);
    expect(result.trackChangesActivatedForBatch).toBe(true);
  });

  it("reports a Word error as a command error even when its text names a content control", async () => {
    const orchestrator = makeOrchestrator();
    const suggestion = makeSuggestion("s-word-error");
    hoistedCommandMocks.execute.mockResolvedValueOnce({
      success: false,
      commandId: "s-word-error",
      error: "GeneralException: the content control cannot be modified",
    });

    const result = await orchestrator.run([suggestion]);

    expect(result.failedSuggestions).toEqual([
      {
        suggestion,
        reason: "command-error",
        message: "GeneralException: the content control cannot be modified",
      },
    ]);
  });

  it("carries the locate diagnosis of a command into its not-found failure", async () => {
    const orchestrator = makeOrchestrator();
    const suggestion = makeSuggestion("s-stale");
    const locateFailure = { stage: "context" as const, observedText: "El reloj y audífonos." };
    hoistedCommandMocks.execute.mockResolvedValueOnce({
      success: false,
      commandId: "s-stale",
      error: "Anchor no encontrado en el contexto",
      locateFailure,
    });

    const result = await orchestrator.run([suggestion]);

    expect(result.failedSuggestions).toEqual([
      {
        suggestion,
        reason: "not-found",
        message: "Anchor no encontrado en el contexto",
        locateFailure,
      },
    ]);
  });

  it("lists, on each failure, the suggestions this batch applied before it, oldest first", async () => {
    const orchestrator = makeOrchestrator();
    const first = makeSuggestion("s-first");
    const second = makeSuggestion("s-second");
    const failedEarly = makeSuggestion("s-failed-early");
    const failedLate = makeSuggestion("s-failed-late");
    hoistedCommandMocks.execute.mockImplementation(async (suggestion) =>
      suggestion.id.startsWith("s-failed")
        ? {
            success: false,
            commandId: suggestion.id,
            error: "No se pudo aislar el texto insertado",
          }
        : { success: true, commandId: suggestion.id }
    );

    const result = await orchestrator.run([failedLate, second, failedEarly, first]);

    expect(result.failedSuggestions).toEqual([
      {
        suggestion: failedEarly,
        reason: "command-error",
        message: "No se pudo aislar el texto insertado",
        appliedBefore: ["s-first"],
      },
      {
        suggestion: failedLate,
        reason: "command-error",
        message: "No se pudo aislar el texto insertado",
        appliedBefore: ["s-first", "s-second"],
      },
    ]);
  });

  it("continues after failures, classifies reasons, and reports progress", async () => {
    const onProgress = vi.fn();
    const orchestrator = makeOrchestrator({
      getDocumentReviewState: vi
        .fn()
        .mockResolvedValueOnce({
          pendingStylisticArtifacts: 0,
          hasPendingStylisticArtifacts: false,
          trackChangesActive: true,
        })
        .mockResolvedValueOnce({
          pendingStylisticArtifacts: 1,
          hasPendingStylisticArtifacts: true,
          trackChangesActive: true,
        }),
      deriveDocumentState: vi.fn().mockReturnValue("pending-review"),
    });
    const notFound = makeSuggestion("s-not-found");
    const covered = makeSuggestion("s-covered");
    const success = makeSuggestion("s-success");

    hoistedCommandMocks.execute
      .mockResolvedValueOnce({
        success: false,
        commandId: "s-success",
        error: "Anchor no encontrado en el contexto",
        locateFailure: { stage: "context" },
      })
      .mockResolvedValueOnce({
        success: false,
        commandId: "s-covered",
        error: "Anchor cubierto por un Content Control existente",
        coveredByExistingContentControl: true,
      })
      .mockResolvedValueOnce({
        success: true,
        commandId: "s-not-found",
      });

    const result = await orchestrator.run([notFound, covered, success], onProgress);

    expect(result.successCount).toBe(1);
    expect(result.failedSuggestions).toEqual([
      {
        suggestion: success,
        reason: "not-found",
        message: "Anchor no encontrado en el contexto",
        locateFailure: { stage: "context" },
      },
      {
        suggestion: covered,
        reason: "covered-by-existing-cc",
        message: "Anchor cubierto por un Content Control existente",
      },
    ]);
    expect(onProgress).toHaveBeenNthCalledWith(
      1,
      "applying",
      1,
      3,
      "Aplicando sugerencia 1 de 3..."
    );
    expect(onProgress).toHaveBeenNthCalledWith(
      3,
      "applying",
      3,
      3,
      "Aplicando sugerencia 3 de 3..."
    );
  });
});

function makeOrchestrator(
  overrides: Partial<{
    ensureTrackChangesActive: () => Promise<boolean>;
    getDocumentReviewState: () => Promise<{
      pendingStylisticArtifacts: number;
      hasPendingStylisticArtifacts: boolean;
      trackChangesActive: boolean;
    }>;
    deriveDocumentState: () => "idle" | "pending-review" | "ready-to-disable-track-changes";
    readDocumentText: () => Promise<string>;
  }> = {}
): BatchApplyOrchestrator {
  return new BatchApplyOrchestrator({
    ensureTrackChangesActive: vi.fn().mockResolvedValue(false),
    getDocumentReviewState: vi.fn().mockResolvedValue({
      pendingStylisticArtifacts: 0,
      hasPendingStylisticArtifacts: false,
      trackChangesActive: true,
    }),
    deriveDocumentState: vi.fn().mockReturnValue("idle"),
    ...(overrides as object),
  });
}

function makeSuggestion(id: string, type: Suggestion["type"] = "track-change"): Suggestion {
  return {
    id,
    anchor: `anchor-${id}`,
    context: `context-${id}`,
    suggestedText: type === "track-change" ? `replacement-${id}` : undefined,
    justification: "justification",
    category: "category",
    severity: "medium",
    type,
  };
}

function makeSuggestionAt(id: string, anchor: string, context: string): Suggestion {
  return { ...makeSuggestion(id), anchor, context };
}
