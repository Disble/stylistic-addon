import { describe, expect, it, vi } from "vitest";
import type { DocumentReviewStateInspector } from "../../DocumentReviewStateInspector";
import type { ResolutionObservabilityReporter } from "../../ResolutionObservabilityAdapter";
import { makeReviewState } from "../../__tests__/ResolveSuggestionWorkflowTestHelper";
import {
  buildCcNotFoundOutcome,
  locateWithReviewState,
  toResolveSuggestionOutcome,
} from "../ResolveSuggestionOutcomeBuilder";

/** Builds the reporter and inspector doubles shared by the locate-phase tests. */
function makeLocateCollaborators() {
  const pendingBefore = makeReviewState(2);
  const reporter = {
    emitPhase: vi.fn(async () => undefined),
  } as unknown as ResolutionObservabilityReporter;
  const stateInspector = {
    inspect: vi.fn(async () => pendingBefore),
  } as unknown as DocumentReviewStateInspector;
  return { pendingBefore, reporter, stateInspector };
}

describe("locateWithReviewState", () => {
  it("reports a succeeded locate phase and returns the artifacts with the review state", async () => {
    const { pendingBefore, reporter, stateInspector } = makeLocateCollaborators();
    const selectedCc = {} as Word.ContentControl;
    const context = {} as Word.RequestContext;

    const located = await locateWithReviewState(
      context,
      reporter,
      stateInspector,
      "track-change",
      async () => ({
        candidates: [selectedCc],
        selectedCc,
        locateStatus: "confirmed-pending",
      })
    );

    expect(located).toEqual({
      candidates: [selectedCc],
      selectedCc,
      locateStatus: "confirmed-pending",
      pendingBefore,
    });
    expect(reporter.emitPhase).toHaveBeenNthCalledWith(1, "locate", "started", {
      suggestionType: "track-change",
    });
    expect(reporter.emitPhase).toHaveBeenNthCalledWith(2, "locate", "succeeded", {
      candidateCount: 1,
      selectedCcFound: true,
      locateStatus: "confirmed-pending",
    });
  });

  it("reports a failed locate phase when no wrapper was selected", async () => {
    const { pendingBefore, reporter, stateInspector } = makeLocateCollaborators();

    const located = await locateWithReviewState(
      {} as Word.RequestContext,
      reporter,
      stateInspector,
      "comment-only",
      async () => ({ candidates: [], selectedCc: null, locateStatus: "cc-not-found" })
    );

    expect(located.selectedCc).toBeNull();
    expect(located.pendingBefore).toBe(pendingBefore);
    expect(reporter.emitPhase).toHaveBeenLastCalledWith("locate", "failed", {
      candidateCount: 0,
      selectedCcFound: false,
      locateStatus: "cc-not-found",
    });
  });
});

describe("buildCcNotFoundOutcome", () => {
  it("reports cc-not-found with no change and the same state before and after", () => {
    const pendingBefore = makeReviewState(1);

    expect(buildCcNotFoundOutcome(pendingBefore)).toEqual({
      status: "cc-not-found",
      trackedChangesAffected: 0,
      commentDeleted: false,
      pendingBefore,
      pendingAfter: pendingBefore,
    });
  });
});

describe("toResolveSuggestionOutcome", () => {
  it("keeps the cleanup preview only when the result carries one", () => {
    const pendingBefore = makeReviewState(1);
    const pendingAfter = makeReviewState(0);
    const base = {
      status: "accepted" as const,
      trackedChangesAffected: 2,
      commentDeleted: true,
      pendingAfter,
      documentState: "idle" as const,
    };

    const withPreview = toResolveSuggestionOutcome(
      { ...base, cleanupPreview: { deletable: 1, kept: 2 } },
      pendingBefore
    );
    const withoutPreview = toResolveSuggestionOutcome(base, pendingBefore);

    expect(withPreview).toMatchObject({
      status: "accepted",
      trackedChangesAffected: 2,
      commentDeleted: true,
      pendingBefore,
      pendingAfter,
      cleanupPreview: { deletable: 1, kept: 2 },
    });
    expect("cleanupPreview" in withoutPreview).toBe(false);
  });
});
