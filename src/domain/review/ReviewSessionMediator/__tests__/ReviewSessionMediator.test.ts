import { beforeEach, describe, expect, it, vi } from "vitest";
import type { IDocumentPort, IFeedbackPort } from "../../../ports";
import type { Suggestion } from "../../../suggestion/Suggestion.types";
import type { SuggestionActionResult } from "../../../suggestion/SuggestionResolutionWorkflow";
import { ReviewSessionMediator } from "../ReviewSessionMediator";

/** Builds a suggestion fixture, overridable per test. */
function makeSuggestion(overrides: Partial<Suggestion> = {}): Suggestion {
  return {
    id: "s-1",
    context: "Contexto con texto original.",
    anchor: "texto original",
    suggestedText: "texto sugerido",
    justification: "Mas claro",
    category: "Claridad",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/** Builds a suggestion action result, overridable per test. */
function makeActionResult(overrides: Partial<SuggestionActionResult> = {}): SuggestionActionResult {
  return {
    status: "accepted",
    trackedChangesAffected: 1,
    commentDeleted: true,
    pendingAfter: {
      pendingStylisticArtifacts: 1,
      hasPendingStylisticArtifacts: true,
      trackChangesActive: true,
    },
    documentState: "pending-review",
    ...overrides,
  };
}

describe("ReviewSessionMediator", () => {
  let documentPort: IDocumentPort;
  let mediator: ReviewSessionMediator;

  beforeEach(() => {
    documentPort = {
      getTextToAnalyze: vi.fn(),
      getDocumentUuid: vi.fn().mockResolvedValue("11111111-1111-4111-8111-111111111111"),
      applySuggestions: vi.fn(),
      getCleanupPreview: vi.fn().mockResolvedValue({ deletable: 0, kept: 1 }),
      cleanupResolvedComments: vi.fn(),
      acceptSuggestion: vi.fn(),
      rejectSuggestion: vi.fn(),
      getDocumentReviewState: vi.fn().mockResolvedValue({
        pendingStylisticArtifacts: 0,
        hasPendingStylisticArtifacts: false,
        trackChangesActive: true,
      }),
      disableTrackChanges: vi.fn().mockResolvedValue(undefined),
      navigateToText: vi.fn(),
    } as unknown as IDocumentPort;

    const feedbackPort: IFeedbackPort = {
      sendFeedback: vi.fn().mockResolvedValue(undefined),
    };

    mediator = new ReviewSessionMediator(documentPort, feedbackPort);
  });

  it("rehydrates taskpane state from the document snapshot plus cleanup preview", async () => {
    vi.mocked(documentPort.getCleanupPreview).mockResolvedValueOnce({
      deletable: 2,
      kept: 0,
    });

    const state = await mediator.rehydrateTaskpaneState();

    expect(state).toEqual({
      documentState: "ready-to-disable-track-changes",
      showDisableTrackChangesCta: true,
      showCleanupSection: true,
    });
  });

  it("returns centralized taskpane state after accept resolution", async () => {
    vi.mocked(documentPort.acceptSuggestion).mockResolvedValue(
      makeActionResult({
        pendingAfter: {
          pendingStylisticArtifacts: 0,
          hasPendingStylisticArtifacts: false,
          trackChangesActive: true,
        },
        documentState: "ready-to-disable-track-changes",
      })
    );
    vi.mocked(documentPort.getCleanupPreview).mockResolvedValueOnce({
      deletable: 1,
      kept: 0,
    });

    const result = await mediator.acceptSuggestion(makeSuggestion(), "ok");

    expect(result.taskpaneState).toEqual({
      documentState: "ready-to-disable-track-changes",
      showDisableTrackChangesCta: true,
      showCleanupSection: true,
    });
  });

  it("uses the preview returned with the resolution instead of querying the document again", async () => {
    vi.mocked(documentPort.rejectSuggestion).mockResolvedValue(
      makeActionResult({
        status: "rejected",
        cleanupPreview: { deletable: 2, kept: 1 },
      })
    );

    const result = await mediator.rejectSuggestion(makeSuggestion());

    expect(documentPort.getCleanupPreview).not.toHaveBeenCalled();
    expect(result.taskpaneState.showCleanupSection).toBe(true);
  });

  it("derives the hidden cleanup section from a returned zero-deletable preview", async () => {
    vi.mocked(documentPort.acceptSuggestion).mockResolvedValue(
      makeActionResult({ cleanupPreview: { deletable: 0, kept: 4 } })
    );

    const result = await mediator.acceptSuggestion(makeSuggestion());

    expect(documentPort.getCleanupPreview).not.toHaveBeenCalled();
    expect(result.taskpaneState.showCleanupSection).toBe(false);
  });

  it("falls back to querying the document when the resolution carries no preview", async () => {
    vi.mocked(documentPort.acceptSuggestion).mockResolvedValue(
      makeActionResult({ status: "error" })
    );
    vi.mocked(documentPort.getCleanupPreview).mockResolvedValueOnce({ deletable: 1, kept: 0 });

    const result = await mediator.acceptSuggestion(makeSuggestion());

    expect(documentPort.getCleanupPreview).toHaveBeenCalledOnce();
    expect(result.taskpaneState.showCleanupSection).toBe(true);
  });

  it("does not run deferred orphan cleanup after terminal accept", async () => {
    vi.mocked(documentPort.acceptSuggestion).mockResolvedValue(
      makeActionResult({
        status: "accepted",
      })
    );

    const result = await mediator.acceptSuggestion(makeSuggestion());

    expect(documentPort.cleanupResolvedComments).not.toHaveBeenCalled();
    expect(result.taskpaneState).toEqual({
      documentState: "pending-review",
      showDisableTrackChangesCta: false,
      showCleanupSection: false,
    });
  });

  it("delegates explicit Track Changes deactivation and returns updated taskpane state", async () => {
    vi.mocked(documentPort.getCleanupPreview).mockResolvedValueOnce({
      deletable: 0,
      kept: 0,
    });
    await mediator.rehydrateTaskpaneState();
    vi.mocked(documentPort.getCleanupPreview).mockResolvedValueOnce({
      deletable: 0,
      kept: 0,
    });

    const state = await mediator.disableTrackChanges();

    expect(documentPort.disableTrackChanges).toHaveBeenCalledOnce();
    expect(state).toEqual({
      documentState: "idle",
      showDisableTrackChangesCta: false,
      showCleanupSection: false,
    });
  });
});
