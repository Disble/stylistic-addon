import type { DocumentReviewState } from "../../../../domain/review/DocumentReviewStateMachine";
import type { SuggestionActionResult } from "../../../../domain/suggestion/SuggestionResolutionWorkflow";
import type { DocumentReviewStateInspector } from "../DocumentReviewStateInspector";
import type { LocatedSuggestionArtifacts, ResolveSuggestionOutcome } from "../ResolutionContext";
import type { ResolutionObservabilityReporter } from "../ResolutionObservabilityAdapter";
import type { LocatedWithReviewState } from "./ResolveSuggestionOutcomeBuilder.types";

/**
 * Template-method skeleton both resolve orchestrators share for their first
 * phase: announce the locate phase, run the orchestrator-specific locator,
 * read the review state and report how the locate phase ended.
 *
 * @param context - The active Word request context.
 * @param reporter - Observability reporter that receives the phase events.
 * @param stateInspector - Reads the review state before any mutation.
 * @param suggestionType - Suggestion type recorded on the started event.
 * @param locate - The locator call that differs between the orchestrators.
 * @returns The located artifacts plus the review state read after locating.
 */
export async function locateWithReviewState(
  context: Word.RequestContext,
  reporter: ResolutionObservabilityReporter,
  stateInspector: DocumentReviewStateInspector,
  suggestionType: string,
  locate: (context: Word.RequestContext) => Promise<LocatedSuggestionArtifacts>
): Promise<LocatedWithReviewState> {
  await reporter.emitPhase("locate", "started", { suggestionType });

  const { candidates, selectedCc, locateStatus } = await locate(context);
  const pendingBefore = await stateInspector.inspect(context);

  await reporter.emitPhase("locate", selectedCc ? "succeeded" : "failed", {
    candidateCount: candidates.length,
    selectedCcFound: Boolean(selectedCc),
    locateStatus,
  });

  return { candidates, selectedCc, locateStatus, pendingBefore };
}

/**
 * Builds the outcome returned when no wrapper content control was found.
 *
 * @param pendingBefore - Review state read before the attempt; nothing changed after it.
 * @returns A `cc-not-found` outcome with zero affected changes.
 */
export function buildCcNotFoundOutcome(
  pendingBefore: DocumentReviewState
): ResolveSuggestionOutcome {
  return {
    status: "cc-not-found",
    trackedChangesAffected: 0,
    commentDeleted: false,
    pendingBefore,
    pendingAfter: pendingBefore,
  };
}

/**
 * Converts a workflow action result into the command-facing internal outcome.
 *
 * @param result - The result produced by a resolver or the result factory.
 * @param pendingBefore - Review state read before the resolution started.
 * @returns The outcome that keeps before/after snapshots together.
 */
export function toResolveSuggestionOutcome(
  result: SuggestionActionResult,
  pendingBefore: DocumentReviewState
): ResolveSuggestionOutcome {
  return {
    status: result.status,
    trackedChangesAffected: result.trackedChangesAffected,
    commentDeleted: result.commentDeleted,
    pendingBefore,
    pendingAfter: result.pendingAfter,
    error: result.error,
    executionReport: result.executionReport,
    ...(result.cleanupPreview ? { cleanupPreview: result.cleanupPreview } : {}),
  };
}
