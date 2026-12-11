import type { ResultsPanelCardState, ResultsPanelState } from "./ResultsPanelStore.types";
import type {
  ResultsPanelCardBucket,
  ResultsPanelChipCounts,
  ResultsPanelFilter,
} from "./ResultsPanelFilters.types";

/** Returns the chip bucket that a card contributes to. */
export function getResultsPanelCardBucket(card: ResultsPanelCardState): ResultsPanelCardBucket {
  if (card.isFailed) {
    return "failed";
  }
  if (card.isResolving) {
    // Confirming in Word: nothing is certified yet, so it keeps its severity chip.
    return card.suggestion.severity;
  }
  if (card.cardGroup === "processed") {
    if (card.state === "accepted") return "accepted";
    if (card.state === "rejected") return "rejected";
    return "failed";
  }
  return card.suggestion.severity;
}

/** Counts every chip bucket plus the total in a single pass. */
export function computeResultsPanelChipCounts(
  cards: readonly ResultsPanelCardState[]
): ResultsPanelChipCounts {
  const counts = {
    all: cards.length,
    high: 0,
    medium: 0,
    low: 0,
    accepted: 0,
    rejected: 0,
    failed: 0,
  };
  for (const card of cards) {
    counts[getResultsPanelCardBucket(card)] += 1;
  }
  return counts;
}

/** Returns cards visible under the current filter. */
export function selectResultsPanelVisibleCards(
  cards: readonly ResultsPanelCardState[],
  filter: ResultsPanelFilter
): readonly ResultsPanelCardState[] {
  if (filter === "all") {
    return cards;
  }
  return cards.filter((card) => getResultsPanelCardBucket(card) === filter);
}

/**
 * Whether the author has nothing left to review: the panel shows cards and none
 * is under "Por revisar" (or still being confirmed in Word). Not-applied cards
 * that were not discarded do not count, since nothing can be done with them.
 */
export function selectIsReviewFinished(
  state: Pick<ResultsPanelState, "cards" | "visible">
): boolean {
  return (
    state.visible &&
    state.cards.length > 0 &&
    state.cards.every((card) => card.cardGroup !== "active" && !card.isResolving)
  );
}

/** Whether any card is already processed or not applied, so a new analysis would drop it. */
export function selectHasSettledCards(cards: readonly ResultsPanelCardState[]): boolean {
  return cards.some((card) => card.cardGroup !== "active");
}
