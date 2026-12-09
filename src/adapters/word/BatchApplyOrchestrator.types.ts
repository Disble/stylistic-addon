import type { CommandResult } from "../../domain/DocumentApplication.types";
import type {
  DocumentReviewState,
  DocumentReviewUiState,
} from "../../domain/review/DocumentReviewStateMachine.types";
import type { PendingCommentInserter } from "./apply-comments/PendingCommentExecutor.types";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";

/** Injected capabilities required by the orchestrator. */
export type BatchApplyDependencies = {
  /** Enables Track Changes lazily; returns `true` when newly activated. */
  ensureTrackChangesActive: () => Promise<boolean>;
  /** Returns the current document-derived review state. */
  getDocumentReviewState: () => Promise<DocumentReviewState>;
  /** Derives the explicit UI state from a review snapshot. */
  deriveDocumentState: (state: DocumentReviewState) => DocumentReviewUiState;
  /** Reads the document body text, used to apply hintless suggestions last context first. */
  readDocumentText?: () => Promise<string>;
  /** Optionally refreshes one snapshot hint when local patch reseed is insufficient. */
  rereadSuggestionPositionHint?: (
    suggestion: Suggestion,
    patch: NonNullable<CommandResult["mutationPatch"]>
  ) => Promise<Suggestion["positionHint"] | undefined>;
  /** Inserts the batch's deferred comments in one sync; defaults to `PendingCommentExecutor`. */
  pendingCommentInserter?: PendingCommentInserter;
};

/** Where one applied change sits in a paragraph, before and after it. */
export type ChangeSite = {
  /** Start offset of the changed anchor, the same before and after. */
  start: number;
  /** End offset of the anchor in the paragraph before the change. */
  endBefore: number;
  /** End offset of the text that took its place in the paragraph after. */
  endAfter: number;
};
