import { mergeClasses } from "@fluentui/react-components";
import { RESULTS_SUMMARY_CHIP_SPECS } from "./ResultsSummaryChips.constants";
import type {
  ResultsSummaryChipDescriptor,
  ResultsSummaryChipsClasses,
} from "./ResultsSummaryChips.types";
import type { ResultsPanelChipCounts } from "../../ResultsPanelFilters";

/** Returns the list of chip descriptors to render, hiding state buckets with zero counts. */
export function buildResultsSummaryChips(
  counts: ResultsPanelChipCounts
): readonly ResultsSummaryChipDescriptor[] {
  return RESULTS_SUMMARY_CHIP_SPECS.flatMap(({ ariaPrefix, filter, label, tone }) => {
    const count = counts[filter];
    return filter === "all" || count > 0
      ? [{ filter, label, count, ariaLabel: `${ariaPrefix} (${count})`, tone }]
      : [];
  });
}

/** Returns the merged className for a chip given its active state. */
export function resolveActiveChipClassName(classes: ResultsSummaryChipsClasses): string {
  return mergeClasses(classes.chip, classes.chipActive);
}

/** Returns the base className for an inactive chip. */
export function resolveInactiveChipClassName(classes: ResultsSummaryChipsClasses): string {
  return classes.chip;
}
