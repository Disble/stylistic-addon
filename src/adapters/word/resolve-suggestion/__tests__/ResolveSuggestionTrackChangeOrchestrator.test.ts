import { describe, expect, it, vi } from "vitest";
import type { Suggestion } from "../../../../domain/suggestion/Suggestion.types";
import { stringifyUnknownError } from "../../../../infrastructure/errors/UnknownError.helpers";
import type { DocumentReviewStateInspector } from "../DocumentReviewStateInspector";
import type { ResolutionObservation } from "../ResolutionContext";
import type { ResolutionErrorSerializer } from "../ResolutionErrorParser";
import type { ResolutionObservabilityReporter } from "../ResolutionObservabilityAdapter";
import { ResolveSuggestionTrackChangeOrchestrator } from "../ResolveSuggestionTrackChangeOrchestrator";
import type { ResolveSuggestionResultFactory } from "../ResolveSuggestionResultFactory";
import type { SuggestionLocator } from "../SuggestionLocator";
import type { SuggestionResolutionCleanup } from "../SuggestionResolutionCleanup";
import type { SuggestionResolutionObserver } from "../SuggestionResolutionObserver";

/** Review state before the resolution runs. */
const pendingBefore = {
  pendingStylisticArtifacts: 1,
  hasPendingStylisticArtifacts: true,
  trackChangesActive: true,
};

/** Cleanup preview reported after the resolution. */
const previewAfter = { deletable: 0, kept: 2 };

/** Review state after the resolution runs. */
const pendingAfter = {
  pendingStylisticArtifacts: 0,
  hasPendingStylisticArtifacts: false,
  trackChangesActive: true,
};

/** Builds the minimum valid track-change suggestion contract for orchestration tests. */
function makeTrackChangeSuggestion(): Suggestion {
  return {
    id: "s-cleanup",
    context: "El texto original.",
    anchor: "original",
    suggestedText: "nuevo",
    justification: "Evita ambigüedad.",
    category: "claridad",
    severity: "medium",
    type: "track-change",
  };
}

/** Builds a suggestion that only deletes text. */
function makeDeleteOnlySuggestion(): Suggestion {
  return {
    ...makeTrackChangeSuggestion(),
    id: "s-delete",
    anchor: " a pesar de eso",
    context: "No obstante, siguió sosteniéndola del brazo a pesar de eso.",
    suggestedText: "",
  };
}

/** Builds a suggestion that only changes formatting. */
function makeFormattingSuggestion(): Suggestion {
  return {
    ...makeTrackChangeSuggestion(),
    id: "s-format",
    anchor: "post mortem",
    context: "Ese era el inicio del post mortem reportado por PRIME.",
    suggestedText: "*post mortem*",
  };
}

describe("ResolveSuggestionTrackChangeOrchestrator metadata cleanup", () => {
  it("cleans resolved metadata before final document state inspection", async () => {
    const order: string[] = [];
    const sync = vi.fn(async () => undefined);
    const context = { sync } as unknown as Word.RequestContext;
    let syncCountAtCommentDelete = -1;
    const selectedCc = {} as Word.ContentControl;
    const selectedComment = {
      comment: {} as Word.Comment,
      range: {} as Word.Range,
    };
    const trackedChangesCollection = {
      items: [{} as Word.TrackedChange],
      load: vi.fn(),
      acceptAll: vi.fn(() => order.push("execute")),
      rejectAll: vi.fn(),
    };
    const observation: ResolutionObservation = {
      selectedCc,
      selectedComment,
      trackedChanges: [{} as Word.TrackedChange],
      trackedChangesCollection,
      observationStatus: "confirmed-pending",
    };

    const locator = {
      locateResolutionArtifacts: vi.fn(async () => ({
        candidates: [selectedCc],
        selectedCc,
        locateStatus: "confirmed-pending",
      })),
    } as unknown as SuggestionLocator;
    const observer = {
      observeResolutionCandidates: vi.fn(async () => observation),
    } as unknown as SuggestionResolutionObserver;
    const cleanup = {
      previewCleanupExcludingComment: vi.fn(async () => {
        order.push("cleanup-preview");
        return previewAfter;
      }),
      deleteLocatedStylisticCommentAfterResolution: vi.fn(async () => {
        order.push("cleanup-comment");
        syncCountAtCommentDelete = sync.mock.calls.length;
        return true;
      }),
      deleteResolvedTrackChangeMetadata: vi.fn(async () => {
        order.push("cleanup-metadata");
        return {
          deletedContentControls: [
            "stylistic-operational-wrapper:s-cleanup",
            "stylistic:track-change:s-cleanup",
          ],
          failedContentControls: [],
        };
      }),
    } as unknown as SuggestionResolutionCleanup;
    const stateInspector = {
      inspect: vi.fn(async () => pendingBefore),
      inspectAfterResolution: vi.fn(async () => {
        order.push("inspect-after");
        return pendingAfter;
      }),
    } as unknown as DocumentReviewStateInspector;
    const resultFactory = {
      toResolutionStatus: vi.fn(() => "accepted"),
      buildErrorResult: vi.fn(),
      buildObservationFailureResult: vi.fn(),
    } as unknown as ResolveSuggestionResultFactory;
    const reporter = {
      emitPhase: vi.fn(async () => undefined),
      mergeMetadata: vi.fn((base, extra) => ({ ...base, ...extra })),
    } as unknown as ResolutionObservabilityReporter;
    const errorSerializer = {
      serialize: vi.fn((error: unknown) => ({
        message: stringifyUnknownError(error),
      })),
    } as unknown as ResolutionErrorSerializer;
    const orchestrator = new ResolveSuggestionTrackChangeOrchestrator(
      makeTrackChangeSuggestion(),
      "accept",
      locator,
      cleanup,
      observer,
      resultFactory,
      stateInspector,
      reporter,
      errorSerializer
    );

    const result = await orchestrator.execute(context);

    expect(order).toEqual([
      "execute",
      "cleanup-metadata",
      "inspect-after",
      "cleanup-preview",
      "cleanup-comment",
    ]);
    expect(cleanup.deleteResolvedTrackChangeMetadata).toHaveBeenCalledWith(context);
    expect(cleanup.previewCleanupExcludingComment).toHaveBeenCalledWith(context, selectedComment);
    expect(cleanup.deleteLocatedStylisticCommentAfterResolution).toHaveBeenCalledWith(
      context,
      selectedComment
    );
    expect(result.status).toBe("accepted");
    expect(result.pendingAfter).toBe(pendingAfter);
    expect(result.cleanupPreview).toBe(previewAfter);
    expect(result.commentDeleted).toBe(true);
    // No host sync/load may follow the comment delete.
    expect(sync).toHaveBeenCalledTimes(syncCountAtCommentDelete);
    expect(stateInspector.inspect).toHaveBeenCalledTimes(1);
    expect(reporter.emitPhase).toHaveBeenCalledWith(
      "cleanup-metadata",
      "succeeded",
      expect.objectContaining({ deletedContentControlCount: 2 })
    );
  });

  it("accepts delete-only track-change contracts with empty suggestedText", async () => {
    const context = { sync: vi.fn(async () => undefined) } as unknown as Word.RequestContext;
    const selectedCc = {} as Word.ContentControl;
    const observation: ResolutionObservation = {
      selectedCc,
      selectedComment: null,
      trackedChanges: [{} as Word.TrackedChange],
      trackedChangesCollection: {
        items: [{} as Word.TrackedChange],
        load: vi.fn(),
        acceptAll: vi.fn(),
        rejectAll: vi.fn(),
      },
      observationStatus: "confirmed-pending",
    };
    const locator = {
      locateResolutionArtifacts: vi.fn(async () => ({
        candidates: [selectedCc],
        selectedCc,
        locateStatus: "confirmed-pending",
      })),
    } as unknown as SuggestionLocator;
    const observer = {
      observeResolutionCandidates: vi.fn(async () => observation),
    } as unknown as SuggestionResolutionObserver;
    const cleanup = {
      previewCleanupExcludingComment: vi.fn(async () => previewAfter),
      deleteLocatedStylisticCommentAfterResolution: vi.fn(async () => false),
      deleteResolvedTrackChangeMetadata: vi.fn(async () => ({
        deletedContentControls: [],
        failedContentControls: [],
      })),
    } as unknown as SuggestionResolutionCleanup;
    const stateInspector = {
      inspect: vi.fn(async () => pendingBefore),
      inspectAfterResolution: vi.fn(async () => pendingAfter),
    } as unknown as DocumentReviewStateInspector;
    const resultFactory = {
      toResolutionStatus: vi.fn(() => "accepted"),
      buildErrorResult: vi.fn(),
      buildObservationFailureResult: vi.fn(),
    } as unknown as ResolveSuggestionResultFactory;
    const reporter = {
      emitPhase: vi.fn(async () => undefined),
      mergeMetadata: vi.fn((base, extra) => ({ ...base, ...extra })),
    } as unknown as ResolutionObservabilityReporter;
    const errorSerializer = {
      serialize: vi.fn((error: unknown) => ({
        message: stringifyUnknownError(error),
      })),
    } as unknown as ResolutionErrorSerializer;

    const orchestrator = new ResolveSuggestionTrackChangeOrchestrator(
      makeDeleteOnlySuggestion(),
      "accept",
      locator,
      cleanup,
      observer,
      resultFactory,
      stateInspector,
      reporter,
      errorSerializer
    );

    const result = await orchestrator.execute(context);

    expect(result.status).toBe("accepted");
    expect(resultFactory.buildErrorResult).not.toHaveBeenCalled();
  });

  it("accepts formatting track-change contracts encoded as markdown", async () => {
    const context = { sync: vi.fn(async () => undefined) } as unknown as Word.RequestContext;
    const selectedCc = {} as Word.ContentControl;
    const observation: ResolutionObservation = {
      selectedCc,
      selectedComment: null,
      trackedChanges: [{} as Word.TrackedChange],
      trackedChangesCollection: {
        items: [{} as Word.TrackedChange],
        load: vi.fn(),
        acceptAll: vi.fn(),
        rejectAll: vi.fn(),
      },
      observationStatus: "confirmed-pending",
    };
    const locator = {
      locateResolutionArtifacts: vi.fn(async () => ({
        candidates: [selectedCc],
        selectedCc,
        locateStatus: "confirmed-pending",
      })),
    } as unknown as SuggestionLocator;
    const observer = {
      observeResolutionCandidates: vi.fn(async () => observation),
    } as unknown as SuggestionResolutionObserver;
    const cleanup = {
      previewCleanupExcludingComment: vi.fn(async () => previewAfter),
      deleteLocatedStylisticCommentAfterResolution: vi.fn(async () => false),
      deleteResolvedTrackChangeMetadata: vi.fn(async () => ({
        deletedContentControls: [],
        failedContentControls: [],
      })),
    } as unknown as SuggestionResolutionCleanup;
    const stateInspector = {
      inspect: vi.fn(async () => pendingBefore),
      inspectAfterResolution: vi.fn(async () => pendingAfter),
    } as unknown as DocumentReviewStateInspector;
    const resultFactory = {
      toResolutionStatus: vi.fn(() => "accepted"),
      buildErrorResult: vi.fn(),
      buildObservationFailureResult: vi.fn(),
    } as unknown as ResolveSuggestionResultFactory;
    const reporter = {
      emitPhase: vi.fn(async () => undefined),
      mergeMetadata: vi.fn((base, extra) => ({ ...base, ...extra })),
    } as unknown as ResolutionObservabilityReporter;
    const errorSerializer = {
      serialize: vi.fn((error: unknown) => ({
        message: stringifyUnknownError(error),
      })),
    } as unknown as ResolutionErrorSerializer;

    const orchestrator = new ResolveSuggestionTrackChangeOrchestrator(
      makeFormattingSuggestion(),
      "accept",
      locator,
      cleanup,
      observer,
      resultFactory,
      stateInspector,
      reporter,
      errorSerializer
    );

    const result = await orchestrator.execute(context);

    expect(result.status).toBe("accepted");
    expect(resultFactory.buildErrorResult).not.toHaveBeenCalled();
  });

  it("keeps the comment untouched and skips preview when execution fails", async () => {
    const harness = makeHarness({
      executeThrows: true,
    });

    const result = await harness.orchestrator.execute(harness.context);

    expect(harness.resultFactory.buildErrorResult).toHaveBeenCalled();
    expect(harness.cleanup.deleteLocatedStylisticCommentAfterResolution).not.toHaveBeenCalled();
    expect(harness.cleanup.previewCleanupExcludingComment).not.toHaveBeenCalled();
    expect(result.status).toBe("error");
  });

  it("still deletes the comment as the last operation when metadata cleanup fails", async () => {
    const harness = makeHarness({ metadataFails: true });

    const result = await harness.orchestrator.execute(harness.context);

    expect(result.status).toBe("error");
    expect(harness.cleanup.previewCleanupExcludingComment).not.toHaveBeenCalled();
    expect(harness.order[harness.order.length - 1]).toBe("cleanup-comment");
    expect(harness.cleanup.deleteLocatedStylisticCommentAfterResolution).toHaveBeenCalledOnce();
  });

  it("deletes the comment and rethrows when a read between execute and comment delete throws", async () => {
    const harness = makeHarness({ inspectAfterThrows: true });

    await expect(harness.orchestrator.execute(harness.context)).rejects.toThrow("inspect boom");

    expect(harness.order[harness.order.length - 1]).toBe("cleanup-comment");
  });

  it("propagates comment delete errors raised by the last host operation", async () => {
    const harness = makeHarness({ commentDeleteThrows: true });

    await expect(harness.orchestrator.execute(harness.context)).rejects.toThrow("delete boom");
  });
});

/** Options that shape the fake environment of one test. */
type HarnessOptions = {
  executeThrows?: boolean;
  metadataFails?: boolean;
  inspectAfterThrows?: boolean;
  commentDeleteThrows?: boolean;
};

/** Builds an orchestrator whose collaborators record the order of host-facing steps. */
function makeHarness(options: HarnessOptions) {
  const order: string[] = [];
  const context = {
    sync: vi.fn(async () => {
      order.push("sync");
    }),
  } as unknown as Word.RequestContext;
  const selectedCc = {} as Word.ContentControl;
  const selectedComment = { comment: {} as Word.Comment, range: {} as Word.Range };
  const observation: ResolutionObservation = {
    selectedCc,
    selectedComment,
    trackedChanges: [{} as Word.TrackedChange],
    trackedChangesCollection: {
      items: [{} as Word.TrackedChange],
      load: vi.fn(),
      acceptAll: vi.fn(() => {
        order.push("execute");
        if (options.executeThrows) {
          throw new Error("execute boom");
        }
      }),
      rejectAll: vi.fn(),
    },
    observationStatus: "confirmed-pending",
  };
  const locator = {
    locateResolutionArtifacts: vi.fn(async () => ({
      candidates: [selectedCc],
      selectedCc,
      locateStatus: "confirmed-pending",
    })),
  } as unknown as SuggestionLocator;
  const observer = {
    observeResolutionCandidates: vi.fn(async () => observation),
  } as unknown as SuggestionResolutionObserver;
  const cleanup = {
    previewCleanupExcludingComment: vi.fn(async () => {
      order.push("cleanup-preview");
      return previewAfter;
    }),
    deleteLocatedStylisticCommentAfterResolution: vi.fn(async () => {
      order.push("cleanup-comment");
      if (options.commentDeleteThrows) {
        throw new Error("delete boom");
      }
      return true;
    }),
    deleteResolvedTrackChangeMetadata: vi.fn(async () => ({
      deletedContentControls: [],
      failedContentControls: options.metadataFails ? [{ tag: "t", error: "nope" }] : [],
    })),
  } as unknown as SuggestionResolutionCleanup;
  const stateInspector = {
    inspect: vi.fn(async () => pendingBefore),
    inspectAfterResolution: vi.fn(async () => {
      order.push("inspect-after");
      if (options.inspectAfterThrows) {
        throw new Error("inspect boom");
      }
      return pendingAfter;
    }),
  } as unknown as DocumentReviewStateInspector;
  const resultFactory = {
    toResolutionStatus: vi.fn(() => "accepted"),
    buildErrorResult: vi.fn((error: string) => ({
      status: "error",
      trackedChangesAffected: 0,
      commentDeleted: false,
      pendingAfter,
      documentState: "pending-review",
      error,
    })),
    buildObservationFailureResult: vi.fn(),
  } as unknown as ResolveSuggestionResultFactory;
  const reporter = {
    emitPhase: vi.fn(async () => undefined),
    mergeMetadata: vi.fn((base, extra) => ({ ...base, ...extra })),
  } as unknown as ResolutionObservabilityReporter;
  const errorSerializer = {
    serialize: vi.fn((error: unknown) => ({ message: stringifyUnknownError(error) })),
  } as unknown as ResolutionErrorSerializer;
  const orchestrator = new ResolveSuggestionTrackChangeOrchestrator(
    makeTrackChangeSuggestion(),
    "accept",
    locator,
    cleanup,
    observer,
    resultFactory,
    stateInspector,
    reporter,
    errorSerializer
  );

  return { orchestrator, context, cleanup, resultFactory, order };
}
