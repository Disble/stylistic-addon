import type {
  DocumentReviewState,
  DocumentReviewUiState,
} from "../../domain/review/DocumentReviewStateMachine.types";

/** Injected capabilities required by the orchestrator. */
export type BatchApplyDependencies = {
  /** Enables Track Changes lazily; returns `true` when newly activated. */
  ensureTrackChangesActive: () => Promise<boolean>;

  /** Returns the current document-derived review state. */
  getDocumentReviewState: () => Promise<DocumentReviewState>;

  /** Derives the explicit UI state from a review snapshot. */
  deriveDocumentState: (state: DocumentReviewState) => DocumentReviewUiState;
};
