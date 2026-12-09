import type { DocumentReviewState } from "../../../domain/review/DocumentReviewStateMachine.types";
import type {
  CleanupPreview,
  SuggestionActionResult,
} from "../../../domain/suggestion/SuggestionResolutionWorkflow.types";
import type { DocumentReviewStateInspector } from "./DocumentReviewStateInspector";
import type { CommentOnlyResolutionRequest } from "./ResolutionContext";
import type { ResolveSuggestionResultFactory } from "./ResolveSuggestionResultFactory";
import type { SuggestionResolutionCleanup } from "./SuggestionResolutionCleanup";

/** Owns the comment-only branch once the anchor CC and comment are known. */
export class CommentOnlySuggestionResolver {
  constructor(
    private readonly suggestionId: string,
    private readonly resultFactory: ResolveSuggestionResultFactory,
    private readonly stateInspector: DocumentReviewStateInspector,
    private readonly cleanup: SuggestionResolutionCleanup
  ) {}

  /**
   * Resolves a comment-only suggestion: delete the anchor, inspect, compute the
   * cleanup preview, and delete the Stylistic comment as the LAST host operation
   * so the click does not wait for Word's background comment layout.
   */
  async resolve({
    context,
    cc,
    colocatedComment,
    pendingBefore,
  }: CommentOnlyResolutionRequest): Promise<SuggestionActionResult> {
    let pendingAfter: DocumentReviewState;
    let cleanupPreview: CleanupPreview | undefined;

    try {
      cc.delete(true);
      await context.sync();
      pendingAfter = await this.stateInspector.inspect(context);
      cleanupPreview = await this.cleanup.previewCleanupExcludingComment(context, colocatedComment);
    } catch (error) {
      await this.deleteCommentBestEffort(context, colocatedComment);
      throw error;
    }

    const commentDeleted = await this.cleanup.deleteLocatedStylisticComment(
      context,
      colocatedComment
    );

    console.log(
      `🗨️ [CommentOnlySuggestionResolver] "${this.suggestionId}": comment-only resolved, comentario eliminado: ${commentDeleted}`
    );

    return this.resultFactory.buildResolutionResult(
      this.resultFactory.toResolutionStatus(),
      0,
      commentDeleted,
      pendingBefore,
      pendingAfter,
      undefined,
      undefined,
      cleanupPreview
    );
  }

  /** Removes the located comment while another failure is already propagating. */
  private async deleteCommentBestEffort(
    context: Word.RequestContext,
    colocatedComment: CommentOnlyResolutionRequest["colocatedComment"]
  ): Promise<void> {
    try {
      await this.cleanup.deleteLocatedStylisticComment(context, colocatedComment);
    } catch {
      // The original failure is the one the workflow must report.
    }
  }
}
