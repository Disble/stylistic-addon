import { create } from "zustand";
import type { ResultsPanelSession, ResultsPanelState } from "./ResultsPanelStore.types";

/** Initial hidden state for the taskpane results panel store. */
export const INITIAL_RESULTS_PANEL_STATE: ResultsPanelState = {
  activeFilter: "all",
  cards: [],
  summaryText: "",
  visible: false,
};

/** How long a toast stays on screen before it disappears by itself. */
export const RESULTS_PANEL_TOAST_DURATION_MS = 6000;

/** Notice shown when a new analysis replaced the settled cards of an earlier review. */
export const NEW_REVIEW_NOTICE =
  "Empezó una revisión nueva. La anterior se cerró y su historial ya no se guarda.";

/** Label of the toast button that brings discarded cards back. */
export const UNDO_DISCARD_LABEL = "Deshacer";

/** Note shown on a card whose suggestion was settled in Word without Stylistic. */
export const RESOLVED_OUTSIDE_STYLISTIC_NOTE = "Resuelta fuera de Stylistic.";

/** Zustand store holding the reactive results-panel state. */
export const useResultsPanelStore = create<ResultsPanelState>()(() => INITIAL_RESULTS_PANEL_STATE);

/** Mutable bookkeeping the panel actions share: current context, toast timer and toast counter. */
export const RESULTS_PANEL_SESSION: ResultsPanelSession = {
  context: { isSelection: false },
  toastTimer: undefined,
  toastCounter: 0,
};
