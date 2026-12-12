import type { DiscardedLedgerEntry } from "../../domain/review/ReviewLedger";
import type {
  Suggestion,
  SuggestionNavigationResult,
} from "../../domain/suggestion/Suggestion.types";
import type { SuggestionResolutionMediatorResult } from "../../domain/suggestion/SuggestionResolutionWorkflow";

/** Business-layer capabilities needed to render and interact with cards. */
export type ResultsPanelDeps = {
  navigateToText: (target: Suggestion) => Promise<SuggestionNavigationResult>;
  acceptSuggestion: (
    suggestion: Suggestion,
    comment?: string
  ) => Promise<SuggestionResolutionMediatorResult>;
  rejectSuggestion: (
    suggestion: Suggestion,
    comment?: string
  ) => Promise<SuggestionResolutionMediatorResult>;
  /** Removes discarded not-applied suggestions from the review memory; resolves with what was removed. */
  discardSuggestions: (
    suggestionIds: readonly string[]
  ) => Promise<readonly DiscardedLedgerEntry[]>;
  /** Puts back what `discardSuggestions` removed, unchanged, when the author undoes the discard. */
  reinstateSuggestions: (discarded: readonly DiscardedLedgerEntry[]) => Promise<void>;
};
