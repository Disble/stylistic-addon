import type {
  DocumentReviewState,
  DocumentReviewUiState,
} from "./review/DocumentReviewStateMachine.types";
import type { Suggestion } from "./suggestion/Suggestion.types";

/** Machine-readable failure reasons for one suggestion application attempt. */
export type SuggestionApplicationFailureReason =
  | "not-found"
  | "ambiguous"
  | "conflict"
  | "paragraph-changed"
  | "unsupported-paragraph-edit"
  | "covered-by-existing-cc"
  | "command-error";

/** Search stage at which a suggestion could not be located in the document. */
export type LocateFailureStage = "context" | "anchor";

/**
 * Why a suggestion could not be placed, captured for debugging only.
 *
 * `context` means the suggestion's context is not in the analysed text;
 * `anchor` means the context is there but the anchor is not inside it.
 */
export interface LocateFailureDiagnosis {
  stage: LocateFailureStage;
}

/** The failure reasons the hub's apply-failure log takes. */
export type ReportedApplyFailureReason = Extract<
  SuggestionApplicationFailureReason,
  "not-found" | "covered-by-existing-cc" | "command-error"
>;

/** One suggestion that could not be applied, reported for later debugging. */
export interface ApplyFailureReport {
  suggestionId: string;
  documentId: string;
  reason: ReportedApplyFailureReason;
  /** `unknown` when the failure did not carry a locate diagnosis. */
  stage: LocateFailureStage | "unknown";
  message: string;
  /** Suggestions the same batch applied before this one, oldest first. */
  appliedBefore?: string[];
}

/** One failed suggestion application with preserved reason and message. */
export interface SuggestionApplicationFailure {
  /** The suggestion that could not be applied. */
  suggestion: Suggestion;

  /** Stable failure reason used by UI and telemetry. */
  reason: SuggestionApplicationFailureReason;

  /** Human-readable adapter message captured at the failure boundary. */
  message: string;

  /** Locate diagnosis when the suggestion could not be found in the document. */
  locateFailure?: LocateFailureDiagnosis;

  /** Ids the same batch applied before this failure, oldest first; absent when none. */
  appliedBefore?: string[];
}

/** Result of attempting to insert suggestions as tracked changes in Word. */
export interface InsertionResult {
  /** Number of suggestions successfully applied as tracked changes. */
  successCount: number;

  /** Suggestions that failed to apply, with preserved failure semantics. */
  failedSuggestions: SuggestionApplicationFailure[];
}

/**
 * A Stylistic comment that an apply batch left for later insertion. Word lays
 * comments out in the background and the next host read waits for that layout,
 * so the task pane inserts them only after it has shown the results.
 */
export type PendingSuggestionComment = {
  /** Id of the suggestion the comment belongs to. */
  suggestionId: string;
  /** Tag of the content control whose range the comment annotates. */
  tag: string;
  /** Comment text (`[Category]\njustification`). */
  content: string;
};

/** Batch insertion result enriched with document-review semantics. */
export interface ApplySuggestionsResult extends InsertionResult {
  /** Document-derived review state after the batch finishes. */
  pendingAfter: DocumentReviewState;

  /** Explicit document-review UI state after the batch finishes. */
  documentState: DocumentReviewUiState;

  /** Whether this batch had to activate Track Changes lazily. */
  trackChangesActivatedForBatch: boolean;

  /** Comments of the applied suggestions, not yet inserted; see `IDocumentPort.insertPendingComments`. */
  pendingComments: PendingSuggestionComment[];
}

/** Result of applying one suggestion to the document. */
export interface CommandResult {
  /** Whether the command completed successfully. */
  success: boolean;

  /** The ID of the command that produced this result. */
  commandId: string;

  /** Error message if `success` is false. */
  error?: string;

  /** Why the command failed; a failure without one is a `command-error`. */
  failureReason?: SuggestionApplicationFailureReason;
}
