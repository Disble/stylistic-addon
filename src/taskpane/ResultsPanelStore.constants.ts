import type { ResultsPanelState } from "./ResultsPanelStore.types";

/** Initial hidden state for the taskpane results panel store. */
export const INITIAL_RESULTS_PANEL_STATE: ResultsPanelState = {
  activeFilter: "all",
  cards: [],
  summaryText: "",
  visible: false,
};

/** Note shown on a card whose suggestion was settled in Word without Stylistic. */
export const RESOLVED_OUTSIDE_STYLISTIC_NOTE = "Resuelta fuera de Stylistic.";
