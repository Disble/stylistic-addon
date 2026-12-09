import type { SuggestionApplicationFailure } from "../domain/DocumentApplication.types";
import type { LedgerEntry } from "../domain/review/ReviewLedger.types";
import type { Suggestion, SuggestionState } from "../domain/suggestion/Suggestion.types";
import { mapResultStatusToState } from "../domain/suggestion/SuggestionStateMachine";
import type { SuggestionActionResult } from "../domain/suggestion/SuggestionResolutionWorkflow.types";
import { RESOLVED_OUTSIDE_STYLISTIC_NOTE } from "./ResultsPanelStore.constants";
import type { ResultsCardGroup, ResultsPanelCardState } from "./ResultsPanelStore.types";

/** Builds the cards of a fresh analysis: failed applies are inert, the rest await the author. */
export function createInitialCards(
  suggestions: Suggestion[],
  failedSuggestions: SuggestionApplicationFailure[]
): ResultsPanelCardState[] {
  return suggestions.map((suggestion) => {
    const failure = failedSuggestions.find((entry) => entry.suggestion.id === suggestion.id);
    return createCard(suggestion, failure);
  });
}

/**
 * Builds cards from review-ledger entries, giving each the card the store would
 * hold had the author seen the same history in one session.
 */
export function createCardsFromLedger(entries: readonly LedgerEntry[]): ResultsPanelCardState[] {
  return entries.map((entry) => {
    const suggestion: Suggestion = entry.suggestion;
    const { review } = entry;

    switch (review.kind) {
      case "pending":
      case "resolution-requested":
        return createCard(suggestion, undefined);
      case "apply-failed":
        return createCard(suggestion, {
          suggestion,
          reason: review.reason,
          message: review.message,
          ...(review.stage ? { locateFailure: { stage: review.stage } } : {}),
        });
      case "resolved":
        return createProcessedCard(
          suggestion,
          review.action === "accept" ? "accepted" : "rejected",
          undefined
        );
      case "closed":
        return review.status === "resolved-outside-stylistic"
          ? createProcessedCard(suggestion, "unobservable", RESOLVED_OUTSIDE_STYLISTIC_NOTE)
          : createProcessedCard(
              suggestion,
              mapResultStatusToState(review.status),
              getResolutionNote(mapResultStatusToState(review.status), review.status)
            );
    }
  });
}

/** Orders cards by lifecycle group, keeping each group's relative order. */
export function sortCards(cards: readonly ResultsPanelCardState[]): ResultsPanelCardState[] {
  const groups: Record<ResultsCardGroup, ResultsPanelCardState[]> = {
    active: [],
    processed: [],
    "not-found": [],
  };

  for (const card of cards) {
    groups[card.cardGroup].push(card);
  }

  return [...groups.active, ...groups.processed, ...groups["not-found"]];
}

/** The note a card shows after a resolution outcome, if the outcome needs one. */
export function getResolutionNote(
  nextState: SuggestionState,
  status: SuggestionActionResult["status"]
): string | undefined {
  switch (nextState) {
    case "identity-lost":
      return "(metadata inconsistente; reanalizá la sugerencia)";
    case "ambiguous-location":
    case "mixed-group":
      return "(resolución ambigua; reanalizá la sugerencia)";
    case "unobservable":
      return "(Word no confirmó la resolución; reintentá)";
    case "error":
      if (status === "cc-not-found") {
        return "(aplicación falló)";
      }
      return "(no se pudo resolver; reintentá)";
    default:
      return undefined;
  }
}

function createCard(
  suggestion: Suggestion,
  failure: SuggestionApplicationFailure | undefined
): ResultsPanelCardState {
  const isNotFoundFailure = failure?.reason === "not-found";

  return {
    cardGroup: isNotFoundFailure ? "not-found" : "active",
    feedbackComment: "",
    feedbackOpen: false,
    failure,
    hideActions: Boolean(failure),
    isFailed: Boolean(failure),
    isNotFoundFailure,
    isResolving: false,
    state: "pending",
    suggestion,
  };
}

function createProcessedCard(
  suggestion: Suggestion,
  state: SuggestionState,
  resolutionNote: string | undefined
): ResultsPanelCardState {
  return {
    ...createCard(suggestion, undefined),
    cardGroup: "processed",
    hideActions: true,
    resolutionNote,
    state,
  };
}
