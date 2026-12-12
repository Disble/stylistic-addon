import type { CommentOnlySuggestionResolver } from "./CommentOnlySuggestionResolver";
import type { DocumentReviewStateInspector } from "./DocumentReviewStateInspector";
import type { ResolveSuggestionOutcome } from "./ResolutionContext";
import type { ResolutionObservabilityReporter } from "./ResolutionObservabilityAdapter";
import type { ResolveSuggestionResultFactory } from "./ResolveSuggestionResultFactory";
import type { SuggestionLocator } from "./SuggestionLocator";
import {
  buildCcNotFoundOutcome,
  locateWithReviewState,
  toResolveSuggestionOutcome,
} from "./ResolveSuggestionOutcomeBuilder";

/**
 * Orchestrates the dedicated comment-only resolution branch.
 *
 * This workflow intentionally stays outside the tracked-change path: locate the
 * canonical comment-only anchor and its colocated Stylistic comment, then let the
 * resolver delete the anchor CC, preview cleanup and delete the comment last.
 */
export class ResolveSuggestionCommentOnlyOrchestrator {
  constructor(
    private readonly locator: SuggestionLocator,
    private readonly resolver: CommentOnlySuggestionResolver,
    private readonly resultFactory: ResolveSuggestionResultFactory,
    private readonly stateInspector: DocumentReviewStateInspector,
    private readonly observabilityReporter: ResolutionObservabilityReporter
  ) {}

  /** Runs the full comment-only workflow inside the active Word batch. */
  async execute(context: Word.RequestContext): Promise<ResolveSuggestionOutcome> {
    const { selectedCc, locateStatus, pendingBefore } = await locateWithReviewState(
      context,
      this.observabilityReporter,
      this.stateInspector,
      "comment-only",
      (ctx) => this.locator.locateCommentOnlyArtifacts(ctx)
    );

    if (locateStatus === "ambiguous-location") {
      const result = await this.resultFactory.buildObservationFailureResult(
        context,
        locateStatus,
        pendingBefore
      );
      return toResolveSuggestionOutcome(result, pendingBefore);
    }

    if (!selectedCc) {
      return buildCcNotFoundOutcome(pendingBefore);
    }

    const colocatedComment = await this.locator.findColocatedStylisticComment(context, selectedCc);
    const result = await this.resolver.resolve({
      context,
      cc: selectedCc,
      colocatedComment,
      pendingBefore,
    });

    return toResolveSuggestionOutcome(result, pendingBefore);
  }
}
