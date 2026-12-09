import type { SuggestionApplicationFailure } from "../DocumentApplication.types";
import type { Suggestion } from "../suggestion/Suggestion.types";
import { PRE_MUTATION_RESOLUTION_PHASES } from "./ReviewLedger.constants";
import type {
  LedgerEntry,
  LedgerReviewRecord,
  LedgerSuggestion,
  RecordedResolution,
} from "./ReviewLedger.types";

/** Drops transient apply hints so only the suggestion's own content is persisted. */
export function toLedgerSuggestion(suggestion: Suggestion): LedgerSuggestion {
  const { positionHint: _positionHint, ...persisted } = suggestion;
  return persisted;
}

/** Review record of a freshly applied suggestion, from its apply failure if any. */
export function toAppliedReviewRecord(
  failure: SuggestionApplicationFailure | undefined
): LedgerReviewRecord {
  if (!failure) {
    return { kind: "pending" };
  }
  return {
    kind: "apply-failed",
    reason: failure.reason,
    message: failure.message,
    ...(failure.locateFailure ? { stage: failure.locateFailure.stage } : {}),
  };
}

/**
 * Review record after an Accept/Reject attempt.
 *
 * A certified resolution is `resolved`; a fail-closed outcome that left Word
 * untouched and the card terminal is `closed`; a retryable outcome before any
 * mutation stays `pending`. An error after Word may have been mutated stays
 * `resolution-requested`, so the next reconciliation decides from Word itself.
 */
export function toResolutionReviewRecord({
  action,
  result,
}: RecordedResolution): LedgerReviewRecord {
  switch (result.status) {
    case "accepted":
    case "rejected":
      return { kind: "resolved", action };
    case "identity-lost":
    case "ambiguous-location":
    case "mixed-group":
    case "cc-not-found":
      return { kind: "closed", status: result.status };
    case "not-found":
      return { kind: "closed", status: "cc-not-found" };
    case "unobservable":
      return { kind: "pending" };
    case "error":
      return result.errorPhase && PRE_MUTATION_RESOLUTION_PHASES.includes(result.errorPhase)
        ? { kind: "pending" }
        : { kind: "resolution-requested", action };
  }
}

/**
 * Settles one entry against Word: a suggestion whose content control is gone was
 * resolved, either by the interrupted Stylistic request or outside Stylistic.
 */
export function reconcileReviewRecord(
  entry: LedgerEntry,
  presentInWord: boolean
): LedgerReviewRecord {
  const { review } = entry;
  if (review.kind === "pending") {
    return presentInWord ? review : { kind: "closed", status: "resolved-outside-stylistic" };
  }
  if (review.kind === "resolution-requested") {
    return presentInWord ? { kind: "pending" } : { kind: "resolved", action: review.action };
  }
  return review;
}

/** Whether the entry still needs the author or Word to settle it. */
export function isOpenReview(entry: LedgerEntry): boolean {
  return entry.review.kind === "pending" || entry.review.kind === "resolution-requested";
}

/**
 * Combines the entries of several stored ledgers (a document can hold more than
 * one after documents are merged) without losing any: the first copy of each
 * suggestion wins, and entries are ordered oldest first.
 */
export function mergeLedgerEntries(entryLists: readonly LedgerEntry[][]): LedgerEntry[] {
  const seen = new Set<string>();
  const merged = entryLists.flat().filter((entry) => {
    if (seen.has(entry.suggestion.id)) {
      return false;
    }
    seen.add(entry.suggestion.id);
    return true;
  });
  return merged.sort((left, right) => left.recordedAt.localeCompare(right.recordedAt));
}
