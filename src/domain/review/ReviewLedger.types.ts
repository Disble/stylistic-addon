import type {
  LocateFailureStage,
  SuggestionApplicationFailure,
  SuggestionApplicationFailureReason,
} from "../DocumentApplication.types";
import type { Suggestion } from "../suggestion/Suggestion.types";
import type {
  ResolutionPhase,
  SuggestionActionResult,
} from "../suggestion/SuggestionResolutionWorkflow.types";

/** The author's decision on one suggestion. */
export type LedgerResolutionAction = "accept" | "reject";

/** Why a suggestion left the review without Stylistic changing Word for it. */
export type LedgerClosedStatus =
  | "identity-lost"
  | "ambiguous-location"
  | "mixed-group"
  | "cc-not-found"
  | "resolved-outside-stylistic";

/**
 * Where one suggestion stands in the author's review.
 *
 * - `pending`: applied in Word, waiting for the author.
 * - `apply-failed`: the suggestion never reached Word.
 * - `resolution-requested`: the author decided, but Word has not certified it yet.
 * - `resolved`: Word certified the author's decision.
 * - `closed`: processed without a Word change by Stylistic.
 */
export type LedgerReviewRecord =
  | { kind: "pending" }
  | {
      kind: "apply-failed";
      reason: SuggestionApplicationFailureReason;
      message: string;
      stage?: LocateFailureStage;
    }
  | { kind: "resolution-requested"; action: LedgerResolutionAction }
  | { kind: "resolved"; action: LedgerResolutionAction }
  | { kind: "closed"; status: LedgerClosedStatus };

/** One suggestion of one analysis, with its review state. */
export interface LedgerEntry {
  /** Hub analysis that produced the suggestion. */
  analysisId: string;
  /** ISO timestamp of when the analysis was recorded. */
  recordedAt: string;
  /** Whether the analysis covered a selection instead of the whole document. */
  isSelection: boolean;
  suggestion: Suggestion;
  review: LedgerReviewRecord;
}

/** Plain, serializable form of the ledger, as stored in the document. */
export interface ReviewLedgerSnapshot {
  schemaVersion: number;
  /** Entries oldest first. */
  entries: LedgerEntry[];
}

/** A completed analysis, as it was applied to Word. */
export interface RecordedAnalysis {
  analysisId: string;
  isSelection: boolean;
  recordedAt: string;
  /** Every suggestion shown to the author, applied or not. */
  suggestions: Suggestion[];
  /** The suggestions that could not be applied. */
  failures: SuggestionApplicationFailure[];
}

/** The outcome of one Accept/Reject attempt, as returned by the document port. */
export interface RecordedResolution {
  suggestionId: string;
  action: LedgerResolutionAction;
  result: { status: SuggestionActionResult["status"]; errorPhase?: ResolutionPhase };
}

/**
 * The author's click, recorded before Word is asked to resolve it. The author's
 * comment is never stored: it goes to Word, and the ledger travels with the .docx.
 */
export interface RecordedResolutionRequest {
  suggestionId: string;
  action: LedgerResolutionAction;
}

/** Result of settling the ledger against the content controls present in Word. */
export interface LedgerReconciliation<TLedger> {
  ledger: TLedger;
  /** Whether any entry changed and the ledger must be written back. */
  changed: boolean;
}

/** An entry the author discarded, with the position it held so an undo restores it in place. */
export interface DiscardedLedgerEntry {
  /** Index of the entry in the ledger it was removed from. */
  index: number;
  entry: LedgerEntry;
}

/** Result of discarding not-applied suggestions from the ledger. */
export interface LedgerDiscard<TLedger> {
  ledger: TLedger;
  /** The removed entries, oldest first; empty when nothing was discardable. */
  discarded: DiscardedLedgerEntry[];
}

/**
 * What the document holds when the ledger is read.
 *
 * - `absent`: no ledger yet.
 * - `loaded`: a ledger this version understands.
 * - `unsupported`: a ledger written by another schema version; never overwritten.
 * - `unreadable`: a ledger that cannot be parsed; never overwritten.
 */
export type ReviewLedgerLoadResult =
  | { status: "absent" }
  | { status: "loaded"; snapshot: ReviewLedgerSnapshot }
  | { status: "unsupported"; schemaVersion: number }
  | { status: "unreadable"; reason: string };
