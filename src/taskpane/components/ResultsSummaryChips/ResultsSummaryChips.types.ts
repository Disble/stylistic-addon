import type { ResultsPanelChipCounts, ResultsPanelFilter } from "../../ResultsPanelFilters";
import type { ClassSlots } from "../../ClassSlots";

/** Props required to render results-summary filter chips. */
export type ResultsSummaryChipsProps = Readonly<{
  activeFilter: ResultsPanelFilter;
  counts: ResultsPanelChipCounts;
  onFilterChange: (filter: ResultsPanelFilter) => void;
  summaryText: string;
}>;

/** Griffel class slots consumed by the results-summary chips. */
export type ResultsSummaryChipsClasses = ClassSlots<
  "root" | "chip" | "chipActive" | "chipLabel" | "chipCount"
>;

/** View model for one summary chip rendered above the results list. */
export type ResultsSummaryChipDescriptor = Readonly<{
  filter: ResultsPanelFilter;
  label: string;
  count: number;
  ariaLabel: string;
  tone: "neutral" | "danger" | "warning" | "brand" | "success";
}>;

/** Static part of one summary chip; the count and its aria label depend on the results. */
export type ResultsSummaryChipSpec = Pick<
  ResultsSummaryChipDescriptor,
  "filter" | "label" | "tone"
> &
  Readonly<{
    /** Accessible description without the count, e.g. "Mostrar sugerencias aceptadas". */
    ariaPrefix: string;
  }>;
