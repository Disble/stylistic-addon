/* global console */

/**
 * Review Ledger Recording Resolver — Decorator around Accept/Reject that keeps
 * the review ledger in step with each decision.
 *
 * - Enqueues the author's request before Word is asked, without waiting for it.
 * - Enqueues the outcome once Word answers, then returns the inner result as is.
 * - Records an inner failure as an `error` outcome and rethrows it.
 * - Ledger failures never change the resolution result and never throw.
 *
 * @module ReviewLedgerRecordingResolver
 */

import type { Suggestion } from "../suggestion/Suggestion.types";
import type { SuggestionResolutionMediatorResult } from "../suggestion/SuggestionResolutionWorkflow.types";
import type { LedgerResolutionAction } from "./ReviewLedger.types";
import type { ResolutionLedger, SuggestionResolver } from "./ReviewLedgerRecordingResolver.types";

/** Records every Accept/Reject decision in the review ledger. */
export class ReviewLedgerRecordingResolver implements SuggestionResolver {
  constructor(
    private readonly inner: SuggestionResolver,
    private readonly ledger: ResolutionLedger
  ) {}

  acceptSuggestion(
    suggestion: Suggestion,
    comment?: string
  ): Promise<SuggestionResolutionMediatorResult> {
    return this.resolve(suggestion, "accept", comment, () =>
      this.inner.acceptSuggestion(suggestion, comment)
    );
  }

  rejectSuggestion(
    suggestion: Suggestion,
    comment?: string
  ): Promise<SuggestionResolutionMediatorResult> {
    return this.resolve(suggestion, "reject", comment, () =>
      this.inner.rejectSuggestion(suggestion, comment)
    );
  }

  private async resolve(
    suggestion: Suggestion,
    action: LedgerResolutionAction,
    comment: string | undefined,
    delegate: () => Promise<SuggestionResolutionMediatorResult>
  ): Promise<SuggestionResolutionMediatorResult> {
    const suggestionId = suggestion.id;
    this.record(() =>
      this.ledger.recordResolutionRequest({
        suggestionId,
        action,
        ...(comment ? { comment } : {}),
      })
    );

    let result: SuggestionResolutionMediatorResult;
    try {
      result = await delegate();
    } catch (error) {
      this.record(() =>
        this.ledger.recordResolution({ suggestionId, action, result: { status: "error" } })
      );
      throw error;
    }

    this.record(() =>
      this.ledger.recordResolution({
        suggestionId,
        action,
        result: {
          status: result.status,
          ...(result.errorPhase ? { errorPhase: result.errorPhase } : {}),
        },
      })
    );
    return result;
  }

  /** Fires one ledger write and swallows its failure: the ledger never blocks a decision. */
  private record(write: () => Promise<void>): void {
    try {
      write().catch((error: unknown) => {
        console.error("[ReviewLedger] Could not record the resolution.", error);
      });
    } catch (error) {
      console.error("[ReviewLedger] Could not record the resolution.", error);
    }
  }
}
