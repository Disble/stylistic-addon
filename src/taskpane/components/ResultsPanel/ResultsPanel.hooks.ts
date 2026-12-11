import {
  acceptResultsPanelSuggestion,
  discardResultsPanelFailures,
  discardResultsPanelSuggestion,
  navigateResultsPanelSuggestion,
  rejectResultsPanelSuggestion,
  setResultsPanelFeedbackComment,
  setResultsPanelFilter,
  toggleResultsPanelFeedback,
  useResultsPanelStore,
} from "../../ResultsPanelStore";
import {
  computeResultsPanelChipCounts,
  selectResultsPanelVisibleCards,
} from "../../ResultsPanelFilters";
import { useResolutionQueueStore } from "../../ResolutionQueueStore";
import { buildResultsPanelSections } from "./ResultsPanel.helpers";
import { useResultsPanelStyles } from "./ResultsPanel.styles";
import type { ResultsPanelClasses } from "./ResultsPanel.types";

/** Returns Griffel classes for the results panel layout. */
function useResultsPanelClasses(): ResultsPanelClasses {
  const styles = useResultsPanelStyles();
  return {
    root: styles.root,
    list: styles.list,
    empty: styles.empty,
    wordSlow: styles.wordSlow,
    sectionHeader: styles.sectionHeader,
    sectionTitle: styles.sectionTitle,
    sectionCount: styles.sectionCount,
  };
}

/** React hook for the results-panel store, derived selectors, and interaction commands. */
export function useResultsPanel() {
  const state = useResultsPanelStore();
  const classes = useResultsPanelClasses();
  const isWordSlow = useResolutionQueueStore((queue) => queue.isWordSlow);

  const counts = computeResultsPanelChipCounts(state.cards);
  const visibleCards = selectResultsPanelVisibleCards(state.cards, state.activeFilter);

  return {
    activeFilter: state.activeFilter,
    acceptSuggestion: acceptResultsPanelSuggestion,
    cards: state.cards,
    classes,
    counts,
    discardFailures: discardResultsPanelFailures,
    discardSuggestion: discardResultsPanelSuggestion,
    isWordSlow,
    navigateToSuggestion: navigateResultsPanelSuggestion,
    rejectSuggestion: rejectResultsPanelSuggestion,
    setFeedbackComment: setResultsPanelFeedbackComment,
    sections: buildResultsPanelSections(visibleCards),
    setFilter: setResultsPanelFilter,
    summaryText: state.summaryText,
    toast: state.toast,
    toggleFeedback: toggleResultsPanelFeedback,
    visible: state.visible,
    visibleCards,
  };
}
