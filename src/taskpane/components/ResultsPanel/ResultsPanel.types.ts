import type { ResultsCardGroup, ResultsPanelCardState } from "../../ResultsPanelStore.types";

/** One titled group of the results list. */
export type ResultsPanelSection = Readonly<{
  id: ResultsCardGroup;
  title: string;
  count: number;
  cards: readonly ResultsPanelCardState[];
}>;

/** Props accepted by the results panel wrapper. */
export type ResultsPanelProps = Readonly<Record<string, never>>;

/** Griffel class slots consumed by the results panel. */
export type ResultsPanelClasses = Readonly<{
  root: string;
  list: string;
  empty: string;
  wordSlow: string;
  sectionHeader: string;
  sectionTitle: string;
  sectionCount: string;
}>;
