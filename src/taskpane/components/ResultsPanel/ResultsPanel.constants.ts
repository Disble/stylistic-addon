import type { ResultsCardGroup } from "../../ResultsPanelStore.types";

/** Section titles of the results list, in review order. */
export const RESULTS_PANEL_SECTION_TITLES: Readonly<Record<ResultsCardGroup, string>> = {
  active: "Por revisar",
  processed: "Revisadas",
  failed: "No aplicadas",
};

/** Section ids in the order the list shows them. */
export const RESULTS_PANEL_SECTION_ORDER: readonly ResultsCardGroup[] = [
  "active",
  "processed",
  "failed",
];
