/**
 * Port interfaces (Hexagonal Architecture) — define the contracts between
 * the domain/application layer and the infrastructure adapters.
 *
 * These interfaces are the only cross-boundary contracts in the system:
 * - `IDocumentPort` — abstracts all Word document operations.
 * - `IAnalysisPort` — abstracts all analysis backend operations.
 *
 * Benefits:
 * - The pipeline (`domain/pipeline/`) depends only on these interfaces.
 * - Adapters (`adapters/`) implement these interfaces.
 * - Tests can inject mock implementations without touching Office.js or HTTP.
 * - Swapping the backend (e.g., OpenAI direct) or document host (e.g., Google Docs)
 *   requires only a new adapter — zero changes to the pipeline or UI.
 *
 * @module ports
 */

import type {
  ApplyFailureReport,
  ApplySuggestionsResult,
  PendingSuggestionComment,
} from "../DocumentApplication.types";
import type {
  AnalysisReadiness,
  AnalysisRequest,
  AnalysisSnapshot,
} from "../analysis/Analysis.types";
import type { AddressedSuggestion, DocumentSnapshot } from "../addressing/DocumentSnapshot.types";
import type { ProgressCallback, SuggestionMarkingCallback } from "../pipeline/PipelineEvents";
import type { AnalysisProfileId } from "../Profile.types";
import type { DocumentReviewState } from "../review/DocumentReviewStateMachine";
import type { ReviewLedgerLoadResult, ReviewLedgerSnapshot } from "../review/ReviewLedger";
import type { SelectionSnapshot } from "../selection/SelectionSnapshot.types";
import type { Suggestion, SuggestionNavigationResult } from "../suggestion/Suggestion.types";
import type {
  FeedbackPayload,
  ResolutionObservabilityEvent,
  ResolutionObservabilitySnapshot,
  SuggestionActionResult,
} from "../suggestion/SuggestionResolutionWorkflow";
import type { TextSource } from "../TextSource.types";
import type { UserCorrectionPreferences } from "../user-preferences/UserCorrectionPreferences.types";

// ---------------------------------------------------------------------------
// User Preferences Port
// ---------------------------------------------------------------------------

/**
 * Persistent storage boundary for user-level preferences that survive across
 * documents and sessions (e.g., chosen analysis profile, future UI prefs).
 *
 * Adapters MUST be cross-document, per-user — preferences are configuration
 * about the user, not about the document. When a backend-backed implementation
 * arrives, the contract stays the same and only the adapter is swapped.
 */
export interface IUserPreferencesPort {
  /**
   * Returns the user's stored analysis-profile id, or `undefined` when no
   * preference is persisted or the persisted value is not a non-empty string.
   * Implementations MUST NOT validate the id against the domain whitelist —
   * the composition root performs that semantic check before hydrating state.
   */
  getAnalysisProfile(): Promise<string | undefined>;

  /** Persists the user's selected, already-validated analysis-profile id. */
  setAnalysisProfile(value: AnalysisProfileId): Promise<void>;

  /**
   * Returns whether the user allows reporting apply failures to the hub, or
   * `undefined` when the user never chose.
   */
  getApplyFailureReporting(): Promise<boolean | undefined>;

  /** Persists whether apply failures are reported to the hub. */
  setApplyFailureReporting(enabled: boolean): Promise<void>;

  /**
   * Returns whether applied suggestions add Word comments, or `undefined` when
   * the user never chose.
   */
  getWordComments(): Promise<boolean | undefined>;

  /** Persists whether applied suggestions add Word comments. */
  setWordComments(enabled: boolean): Promise<void>;
}

/**
 * Backend-backed boundary for the user's global correction-instruction
 * preferences. Distinct from {@link IUserPreferencesPort} because:
 *
 * - It is server-owned and authenticated, not OfficeRuntime-local.
 * - It carries a backend-echoed max-length contract used for UX validation.
 * - It exposes `null` semantics for the "no instructions" state, so passing
 *   `null` to {@link save} means "clear the persisted value".
 *
 * Adapters MUST translate transport-level failures into a
 * {@link UserCorrectionPreferencesError} with a domain-meaningful reason.
 */
export interface IUserCorrectionPreferencesPort {
  /** Loads the user's current correction-instruction preferences. */
  load(): Promise<UserCorrectionPreferences>;

  /**
   * Persists the user's correction instructions. Sending `null` clears the
   * stored value. The backend trims whitespace and may collapse to `null`.
   */
  save(correctionInstructions: string | null): Promise<UserCorrectionPreferences>;
}

// ---------------------------------------------------------------------------
// Document Port
// ---------------------------------------------------------------------------

/**
 * Contract for all document read/write operations.
 *
 * Implemented by `WordAdapter` for Microsoft Word via Office.js.
 * Could be implemented for Google Docs, LibreOffice, etc. without touching
 * any pipeline or UI code.
 */
export interface IDocumentPort {
  /**
   * Returns the stable document UUID persisted inside the active Word document.
   * Implementations must create and persist one when the document has not been
   * initialized yet.
   */
  getDocumentUuid(): Promise<string>;

  /**
   * Takes the snapshot of the paragraphs to analyze (those of the selection
   * when it holds text, else those of the body) and the text derived from it.
   */
  getTextToAnalyze(): Promise<TextSource>;

  /**
   * Applies addressed suggestions as native review artifacts. A suggestion is
   * applied only at its address, and only while its paragraph still reads as
   * `snapshot` recorded it.
   *
   * @param targets    - Suggestions with the address `addressSuggestions` gave them.
   * @param snapshot   - The snapshot those addresses refer to.
   * @param onProgress - Optional progress callback invoked after each suggestion.
   * @param onMarking  - Optional callback invoked before each suggestion is written,
   *                     numbered from 1 in the order they are written.
   */
  applySuggestions(
    targets: AddressedSuggestion[],
    snapshot: DocumentSnapshot,
    onProgress?: ProgressCallback,
    onMarking?: SuggestionMarkingCallback
  ): Promise<ApplySuggestionsResult>;

  /**
   * Inserts the comments an apply batch left pending, in one batch. Word lays
   * comments out in the background and the next host read waits for it, so the
   * task pane calls this after it has shown the results. Never rejects: a comment
   * that is not inserted is logged, and its suggestion stays applied.
   */
  insertPendingComments(comments: readonly PendingSuggestionComment[]): Promise<void>;

  /**
   * Returns a dry-run summary of the cleanup operation.
   * Used by the task pane to decide whether the cleanup CTA should be visible.
   */
  getCleanupPreview(): Promise<{ deletable: number; kept: number }>;

  /**
   * Deletes Stylistic comments whose tracked changes have been resolved.
   * Never touches comments from other authors.
   */
  cleanupResolvedComments(): Promise<{ deleted: number; kept: number }>;

  /**
   * Accepts all Stylistic tracked changes associated with a suggestion.
   * Also deletes the associated Stylistic comment if present.
   * Returns a result object — never throws.
   *
   * Result contract:
   * - `accepted` means tracked changes and Stylistic cleanup completed atomically
   * - `unobservable` means Word could not prove the suggestion state yet
   * - `identity-lost` means operational-wrapper metadata exists but is incomplete/corrupt
   */
  acceptSuggestion(suggestion: Suggestion): Promise<SuggestionActionResult>;

  /**
   * Rejects all Stylistic tracked changes associated with a suggestion.
   * Also deletes the associated Stylistic comment if present.
   * Returns a result object — never throws.
   *
   * Result contract:
   * - `rejected` means tracked changes and Stylistic cleanup completed atomically
   * - `unobservable` means Word could not prove the suggestion state yet
   * - `identity-lost` means operational-wrapper metadata exists but is incomplete/corrupt
   */
  rejectSuggestion(suggestion: Suggestion): Promise<SuggestionActionResult>;

  /**
   * Inspects the document-derived Stylistic review state.
   * The document is the source of truth for pending artifacts.
   */
  getDocumentReviewState(): Promise<DocumentReviewState>;

  /**
   * Lets the user explicitly disable Word Track Changes after Stylistic pending
   * artifacts reach zero. Never called automatically.
   */
  disableTrackChanges(): Promise<void>;

  /**
   * Subscribes to host selection changes and emits a `SelectionSnapshot` whenever
   * the user updates the active selection. Implementations must emit one initial
   * snapshot synchronously or asynchronously after subscription so the UI can
   * reflect the current state.
   *
   * Returns a function that cancels the subscription.
   */
  subscribeSelectionChanges(listener: (snapshot: SelectionSnapshot) => void): () => void;

  /**
   * Navigates the document view to the real Word artifact for one suggestion.
   * Prefers persisted Stylistic identity and falls back only to strict
   * `context -> anchor` text localization when the artifact no longer exists.
   * It must never use global anchor search for suggestions because selecting the
   * wrong occurrence is more harmful than refusing to navigate.
   * Never throws. Returns a semantic result so the UI can inform the user when
   * no safe navigation target exists.
   */
  navigateToText(target: Suggestion): Promise<SuggestionNavigationResult>;
}

// ---------------------------------------------------------------------------
// Analysis Port
// ---------------------------------------------------------------------------

/**
 * Contract for all AI analysis backend operations.
 *
 * Implemented by `HubAnalysisAdapter` (wrapped with `RetryAnalysisDecorator`).
 * An analysis covers every chunk of one request and is polled as a whole.
 * Methods that talk to the backend throw `AnalysisRequestError` carrying the
 * backend's own explanation.
 */
export interface IAnalysisPort {
  /**
   * Reports whether the backend can analyze right now.
   * Used as a fail-fast gate before starting analysis.
   * Never throws — an unreachable backend is reported as not ready.
   */
  getReadiness(): Promise<AnalysisReadiness>;

  /** Starts analyzing every chunk of the request and returns the new analysis. */
  startAnalysis(request: AnalysisRequest): Promise<AnalysisSnapshot>;

  /** Reads the current state of an analysis started by `startAnalysis()`. */
  getAnalysis(analysisId: string): Promise<AnalysisSnapshot>;

  /** Cancels an analysis and every chunk still running in it. */
  cancelAnalysis(analysisId: string): Promise<void>;
}

// ---------------------------------------------------------------------------
// Feedback Port
// ---------------------------------------------------------------------------

/**
 * Contract for sending user feedback about suggestions.
 *
 * Implemented by `FeedbackAdapter`.
 * Fire-and-forget — never awaited in the UI. Errors must be swallowed silently.
 */
export interface IFeedbackPort {
  /**
   * Sends a feedback payload to the backend.
   * Must execute asynchronously; errors must be swallowed silently.
   */
  sendFeedback(payload: FeedbackPayload): Promise<void>;
}

// ---------------------------------------------------------------------------
// Apply Failure Diagnostics Port
// ---------------------------------------------------------------------------

/**
 * Contract for reporting suggestions that could not be applied to the
 * document, so they can be debugged later.
 *
 * Fire-and-forget and best effort: never awaited by the workflow, and
 * implementations must swallow every failure.
 */
export interface IApplyFailureDiagnosticsPort {
  /** Reports one suggestion that could not be applied. Never throws. */
  reportApplyFailure(report: ApplyFailureReport): Promise<void>;
}

// ---------------------------------------------------------------------------
// Resolution Observability Port
// ---------------------------------------------------------------------------

/**
 * Contract for best-effort resolution observability emitted by workflow phases.
 *
 * Observability must NEVER alter semantic document outcomes. Adapters are
 * expected to swallow transport/storage failures internally or let callers
 * degrade them to warnings.
 */
export interface IResolutionObservabilityPort {
  /** Emits one structured phase event for later debugging or analysis. */
  emitEvent(event: ResolutionObservabilityEvent): Promise<void>;

  /** Captures one structured host-evidence snapshot for forensic debugging. */
  captureSnapshot(snapshot: ResolutionObservabilitySnapshot): Promise<void>;
}

// ---------------------------------------------------------------------------
// Review Ledger Port
// ---------------------------------------------------------------------------

/**
 * Contract for storing the review ledger inside the document itself, so it
 * travels with the file and is saved together with the Word artifacts it
 * describes.
 *
 * Implemented by `WordCustomXmlReviewLedgerAdapter`.
 */
export interface IReviewLedgerPort {
  /** Reads the stored ledger. Throws only when the host cannot be read. */
  load(): Promise<ReviewLedgerLoadResult>;

  /** Replaces the stored ledger with this snapshot. */
  save(snapshot: ReviewLedgerSnapshot): Promise<void>;

  /** Removes the stored ledger. Word artifacts are never touched. */
  clear(): Promise<void>;
}

// ---------------------------------------------------------------------------
// Pending Artifacts Port
// ---------------------------------------------------------------------------

/**
 * Contract for reading which suggestions still have their resolvable artifact
 * in the document (the operational wrapper or the comment-only content control).
 *
 * Implemented by `WordPendingSuggestionArtifactsAdapter`.
 */
export interface IPendingArtifactsPort {
  /** Ids of the suggestions whose resolvable content control is still present. */
  getPendingSuggestionIds(): Promise<ReadonlySet<string>>;
}
