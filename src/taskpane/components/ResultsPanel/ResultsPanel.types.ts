import type { ResultsCardGroup, ResultsPanelCardState } from "../../ResultsPanelStore";
import type { ClassSlots } from "../../ClassSlots";

/** One titled group of the results list. */
export type ResultsPanelSection = Readonly<{
  id: ResultsCardGroup;
  title: string;
  count: number;
  cards: readonly ResultsPanelCardState[];
}>;

/** Griffel class slots consumed by the results panel. */
export type ResultsPanelClasses = ClassSlots<
  "root" | "list" | "empty" | "wordSlow" | "sectionHeader" | "sectionTitle" | "sectionCount"
>;
