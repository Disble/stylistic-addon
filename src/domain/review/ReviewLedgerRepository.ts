/* global console */

/**
 * Review Ledger Repository — the single writer of the document's review ledger.
 *
 * - Reads the stored ledger once, before the first operation, so a write never
 *   replaces a ledger it has not seen.
 * - Applies operations one at a time, in call order.
 * - Never overwrites a ledger it cannot understand (another schema version or
 *   unparseable content); only `clear()` removes it. A failed read skips the
 *   operation and is retried by the next one.
 * - Is best effort: failures are logged and never reach the review workflow;
 *   every operation resolves, with a neutral result when it could not run.
 *
 * @module ReviewLedgerRepository
 */

import type { IPendingArtifactsPort, IReviewLedgerPort } from "../ports";
import { ReviewLedger } from "./ReviewLedger";
import type {
  DiscardedLedgerEntry,
  RecordedAnalysis,
  RecordedResolution,
  RecordedResolutionRequest,
} from "./ReviewLedger.types";
import type {
  ReviewLedgerRepositoryState,
  ReviewLedgerRestoreResult,
} from "./ReviewLedgerRepository.types";

/** Single, ordered writer of the review ledger stored in the document. */
export class ReviewLedgerRepository {
  private state: ReviewLedgerRepositoryState | undefined;
  private tail: Promise<unknown> = Promise.resolve();

  constructor(
    private readonly ledgerPort: IReviewLedgerPort,
    private readonly artifactsPort: IPendingArtifactsPort
  ) {}

  /** Reads the ledger and settles it against Word, writing it back when Word disagreed. */
  restore(): Promise<ReviewLedgerRestoreResult> {
    const failed: ReviewLedgerRestoreResult = { status: "unavailable", reason: "reconcile-failed" };
    return this.enqueue(failed, async (): Promise<ReviewLedgerRestoreResult> => {
      const state = await this.loaded();
      if (state.status === "blocked") {
        return { status: "unavailable", reason: state.reason };
      }
      let idsPresentInWord: ReadonlySet<string>;
      try {
        idsPresentInWord = await this.artifactsPort.getPendingSuggestionIds();
      } catch (error) {
        console.error("[ReviewLedger] Could not read pending artifacts from Word.", error);
        return failed;
      }
      const { ledger, changed } = state.ledger.reconcile(idsPresentInWord);
      if (changed) {
        await this.persist(ledger);
      }
      return { status: "restored", ledger };
    });
  }

  /**
   * Records a completed analysis as applied to Word and resolves with the
   * resulting ledger (earlier open entries included), or `null` when the stored
   * ledger is blocked and nothing was recorded.
   */
  recordAnalysis(analysis: RecordedAnalysis): Promise<ReviewLedger | null> {
    return this.enqueue(null, async () => {
      const state = await this.loaded();
      if (state.status === "blocked") {
        console.warn(`[ReviewLedger] Not recording: stored ledger is ${state.reason}.`);
        return null;
      }
      const next = state.ledger.recordAnalysis(analysis);
      await this.persist(next);
      return next;
    });
  }

  /** Records the author's click before Word is asked to resolve it. */
  recordResolutionRequest(request: RecordedResolutionRequest): Promise<void> {
    return this.mutate((ledger) => ledger.recordResolutionRequest(request));
  }

  /** Records the outcome of an Accept/Reject attempt. */
  recordResolution(resolution: RecordedResolution): Promise<void> {
    return this.mutate((ledger) => ledger.recordResolution(resolution));
  }

  /**
   * Removes the not-applied entries the author discarded and resolves with what
   * was removed (empty when nothing was discardable or the ledger is blocked).
   */
  discard(suggestionIds: readonly string[]): Promise<readonly DiscardedLedgerEntry[]> {
    return this.enqueue<readonly DiscardedLedgerEntry[]>([], async () => {
      const state = await this.loaded();
      if (state.status === "blocked") {
        console.warn(`[ReviewLedger] Not recording: stored ledger is ${state.reason}.`);
        return [];
      }
      const { ledger, discarded } = state.ledger.discard(suggestionIds);
      if (discarded.length > 0) {
        await this.persist(ledger);
      }
      return discarded;
    });
  }

  /** Puts back entries removed by `discard`, unchanged, when the author undoes it. */
  reinstate(discarded: readonly DiscardedLedgerEntry[]): Promise<void> {
    return this.mutate((ledger) => ledger.reinstate(discarded));
  }

  /** Whether any recorded suggestion still waits for the author. */
  hasPendingSuggestions(): Promise<boolean> {
    return this.enqueue(false, async () => {
      const state = await this.loaded();
      return state.status === "ready" && state.ledger.hasPendingSuggestions();
    });
  }

  /** Removes the stored ledger and starts an empty one. Returns whether it was removed. */
  clear(): Promise<boolean> {
    return this.enqueue(false, async () => {
      try {
        await this.ledgerPort.clear();
      } catch (error) {
        console.error("[ReviewLedger] Could not remove the review memory.", error);
        return false;
      }
      this.state = { status: "ready", ledger: ReviewLedger.empty() };
      return true;
    });
  }

  private mutate(change: (ledger: ReviewLedger) => ReviewLedger): Promise<void> {
    return this.enqueue(undefined, async () => {
      const state = await this.loaded();
      if (state.status === "blocked") {
        console.warn(`[ReviewLedger] Not recording: stored ledger is ${state.reason}.`);
        return;
      }
      const next = change(state.ledger);
      if (next !== state.ledger) {
        await this.persist(next);
      }
    });
  }

  private async persist(ledger: ReviewLedger): Promise<void> {
    this.state = { status: "ready", ledger };
    try {
      await this.ledgerPort.save(ledger.toSnapshot());
    } catch (error) {
      console.error("[ReviewLedger] Could not save the review memory.", error);
    }
  }

  private async loaded(): Promise<ReviewLedgerRepositoryState> {
    if (this.state) {
      return this.state;
    }
    try {
      const stored = await this.ledgerPort.load();
      if (stored.status === "loaded") {
        this.state = { status: "ready", ledger: ReviewLedger.fromSnapshot(stored.snapshot) };
      } else if (stored.status === "absent") {
        this.state = { status: "ready", ledger: ReviewLedger.empty() };
      } else {
        this.state = { status: "blocked", reason: stored.status };
      }
    } catch (error) {
      // Not cached: a transient host error must not disable the memory for the session.
      console.error("[ReviewLedger] Could not read the review memory.", error);
      return { status: "blocked", reason: "load-failed" };
    }
    return this.state;
  }

  /** Runs the task after every earlier one; an unexpected throw resolves with `fallback`. */
  private enqueue<T>(fallback: T, task: () => Promise<T>): Promise<T> {
    const run = this.tail.then(task).catch((error: unknown) => {
      console.error("[ReviewLedger] Unexpected review memory failure.", error);
      return fallback;
    });
    this.tail = run;
    return run;
  }
}
