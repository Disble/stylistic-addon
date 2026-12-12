import type { ResultsPanelCardState } from "../ResultsPanelStore";
import type { ResultsPanelCardBucket } from "./ResultsPanelFilters.types";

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
