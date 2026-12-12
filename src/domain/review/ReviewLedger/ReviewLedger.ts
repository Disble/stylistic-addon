/**
 * Review Ledger — the author's review of past analyses, as stored in the document.
 *
 * Word stays the source of truth for what is pending: the ledger only remembers
 * what Word cannot (each suggestion's content and the outcome of each review),
 * and `reconcile()` settles it against the content controls still in Word.
 *
 * The ledger is an immutable value object: every operation returns a new ledger
 * (or the same one when nothing changed).
 *
 * @module ReviewLedger
 */

import { REVIEW_LEDGER_SCHEMA_VERSION } from "./ReviewLedger.constants";
import {
  isOpenReview,
  reconcileReviewRecord,
  toAppliedReviewRecord,
  toResolutionReviewRecord,
} from "./ReviewLedger.helpers";
import type {
  DiscardedLedgerEntry,
  LedgerDiscard,
  LedgerEntry,
  LedgerReconciliation,
  LedgerReviewRecord,
  RecordedAnalysis,
  RecordedResolution,
  RecordedResolutionRequest,
  ReviewLedgerSnapshot,
} from "./ReviewLedger.types";

/** The author's review of past analyses of one document. */
export class ReviewLedger {
  private constructor(private readonly items: readonly LedgerEntry[]) {}

  /** A ledger with no analyses. */
  static empty(): ReviewLedger {
    return new ReviewLedger([]);
  }

  /** Rebuilds a ledger from its stored form. The caller checks the schema version. */
  static fromSnapshot(snapshot: ReviewLedgerSnapshot): ReviewLedger {
    return new ReviewLedger(snapshot.entries.map((entry) => ({ ...entry })));
  }

  /** Entries oldest first. */
  get entries(): readonly LedgerEntry[] {
    return this.items;
  }

  isEmpty(): boolean {
    return this.items.length === 0;
  }

  /** Whether any suggestion still waits for the author or for Word. */
  hasPendingSuggestions(): boolean {
    return this.items.some(isOpenReview);
  }

  /**
   * Records a completed analysis. Open entries of earlier analyses stay, since
   * their marks are still in Word; their settled entries are dropped.
   */
  recordAnalysis(analysis: RecordedAnalysis): ReviewLedger {
    const failures = new Map(analysis.failures.map((failure) => [failure.suggestion.id, failure]));
    const recordedIds = new Set(analysis.suggestions.map((suggestion) => suggestion.id));
    const carried = this.items.filter(
      (entry) => isOpenReview(entry) && !recordedIds.has(entry.suggestion.id)
    );
    const recorded = analysis.suggestions.map(
      (suggestion): LedgerEntry => ({
        analysisId: analysis.analysisId,
        recordedAt: analysis.recordedAt,
        isSelection: analysis.isSelection,
        suggestion,
        review: toAppliedReviewRecord(failures.get(suggestion.id)),
      })
    );
    return new ReviewLedger([...carried, ...recorded]);
  }

  /** Records the author's click before Word is asked to resolve it. */
  recordResolutionRequest(request: RecordedResolutionRequest): ReviewLedger {
    return this.withReview(request.suggestionId, {
      kind: "resolution-requested",
      action: request.action,
    });
  }

  /** Records the outcome of an Accept/Reject attempt. */
  recordResolution(resolution: RecordedResolution): ReviewLedger {
    return this.withReview(resolution.suggestionId, toResolutionReviewRecord(resolution));
  }

  /**
   * Removes the not-applied entries the author discarded. Only apply failures
   * can be discarded: every other entry still has marks in Word or a history
   * the author has not closed.
   */
  discard(suggestionIds: readonly string[]): LedgerDiscard<ReviewLedger> {
    const ids = new Set(suggestionIds);
    const discarded: DiscardedLedgerEntry[] = [];
    const kept: LedgerEntry[] = [];
    this.items.forEach((entry, index) => {
      if (entry.review.kind === "apply-failed" && ids.has(entry.suggestion.id)) {
        discarded.push({ index, entry });
      } else {
        kept.push(entry);
      }
    });
    return { ledger: discarded.length > 0 ? new ReviewLedger(kept) : this, discarded };
  }

  /**
   * Puts discarded entries back, unchanged, at the positions they held. An entry
   * whose suggestion is already in the ledger is skipped.
   */
  reinstate(discarded: readonly DiscardedLedgerEntry[]): ReviewLedger {
    const present = new Set(this.items.map((entry) => entry.suggestion.id));
    const missing = discarded
      .filter(({ entry }) => !present.has(entry.suggestion.id))
      .sort((left, right) => left.index - right.index);
    if (missing.length === 0) {
      return this;
    }
    const entries = [...this.items];
    for (const { index, entry } of missing) {
      entries.splice(Math.min(index, entries.length), 0, entry);
    }
    return new ReviewLedger(entries);
  }

  /**
   * Settles open entries against the suggestion ids whose wrapper or
   * comment-only content control is still in Word. Word wins every disagreement.
   */
  reconcile(idsPresentInWord: ReadonlySet<string>): LedgerReconciliation<ReviewLedger> {
    let changed = false;
    const entries = this.items.map((entry) => {
      const review = reconcileReviewRecord(entry, idsPresentInWord.has(entry.suggestion.id));
      if (review === entry.review) {
        return entry;
      }
      changed = true;
      return { ...entry, review };
    });
    return { ledger: changed ? new ReviewLedger(entries) : this, changed };
  }

  toSnapshot(): ReviewLedgerSnapshot {
    return {
      schemaVersion: REVIEW_LEDGER_SCHEMA_VERSION,
      entries: this.items.map((entry) => ({ ...entry })),
    };
  }

  private withReview(suggestionId: string, review: LedgerReviewRecord): ReviewLedger {
    const index = this.items.findIndex((entry) => entry.suggestion.id === suggestionId);
    if (index < 0) {
      return this;
    }
    const entries = [...this.items];
    entries[index] = { ...entries[index], review };
    return new ReviewLedger(entries);
  }
}
