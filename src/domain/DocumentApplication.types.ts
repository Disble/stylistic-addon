import type {
  DocumentReviewState,
  DocumentReviewUiState,
} from "./review/DocumentReviewStateMachine.types";
import type { Suggestion } from "./suggestion/Suggestion.types";

/** Machine-readable failure reasons for one suggestion application attempt. */
export type SuggestionApplicationFailureReason =
  | "not-found"
  | "covered-by-existing-cc"
  | "command-error";

/** Search stage at which a suggestion could not be located in the document. */
export type LocateFailureStage = "context" | "anchor";

/**
 * Why a suggestion could not be located, captured for debugging only.
 *
 * `context` means the suggestion's context was not found in the document;
 * `anchor` means the context was found but the anchor was not inside it.
 * `observedText` is the text the adapter actually read near the expected spot.
 */
export interface LocateFailureDiagnosis {
  stage: LocateFailureStage;
  observedText?: string;
  /**
   * The context rebased after an earlier change of the batch, present when the
   * adapter searched it after the suggestion's own context missed.
   */
  rebasedContext?: string;
  /** Why `observedText` is missing on a `context` miss. */
  observedTextUnavailable?: ObservedTextUnavailableReason;
}

/**
 * Why a `context` miss carries no observed text: the anchor could not be
 * located in the body, or reading its paragraph failed.
 */
export type ObservedTextUnavailableReason = "anchor-not-found" | "read-failed";

/** One suggestion that could not be applied, reported for later debugging. */
export interface ApplyFailureReport {
  suggestionId: string;
  documentId: string;
  reason: SuggestionApplicationFailureReason;
  /** `unknown` when the failure did not carry a locate diagnosis. */
  stage: LocateFailureStage | "unknown";
  message: string;
  observedText?: string;
  rebasedContext?: string;
  observedTextUnavailable?: ObservedTextUnavailableReason;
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

/** Localized mutation patch captured after a successful real-Word apply. */
export interface ApplyMutationPatch {
  /** Suggestion whose successful apply produced this patch. */
  suggestionId: string;

  /** Snapshot version after this successful mutation has been applied. */
  snapshotVersion: number;

  /** Optional paragraph/local-container identity for localized recovery. */
  paragraphId?: string;

  /** Paragraph or local container text before the mutation. */
  originalText: string;

  /** Paragraph or local container text after the mutation. */
  updatedText: string;

  /** Length delta produced by the replacement in the local text. */
  deltaLength: number;

  /** Snapshot-local start offset of the affected anchor. */
  affectedStart: number;

  /** Snapshot-local end offset of the original affected anchor. */
  affectedEnd: number;

  /**
   * Paragraph text Word exposes after the mutation, tracked changes included.
   * Present only when it was read and differs from `originalText`.
   */
  observedText?: string;
}

/** Type of tracked change operation used by the Word adapter strategy. */
export type ChangeType = "insert" | "delete" | "replace";

/** Result of executing a `DocumentCommand`. */
export interface CommandResult {
  /** Whether the command completed successfully. */
  success: boolean;

  /** The ID of the command that produced this result. */
  commandId: string;

  /** Error message if `success` is false. */
  error?: string;

  /** Optional localized patch returned by successful real-Word apply commands. */
  mutationPatch?: ApplyMutationPatch;

  /** Locate diagnosis when the command failed because its text was not found. */
  locateFailure?: LocateFailureDiagnosis;
}

/** A reversible document operation (Command pattern). */
export interface DocumentCommand {
  /** Stable identifier matching the source suggestion's id. */
  readonly id: string;

  /** Human-readable description for logging and UI. */
  readonly description: string;

  /** Executes the command against the Word document. */
  execute(): Promise<CommandResult>;
}
