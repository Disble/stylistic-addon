import { describe, expect, it, vi } from "vitest";
import { findElements, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../ResultsSummaryChips.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useResultsSummaryChipsStyles: () => styleSlots() };
});

import { ResultsSummaryChips } from "../ResultsSummaryChips";
import type { ResultsSummaryChipsProps } from "../ResultsSummaryChips.types";

/** Builds the chips props: three pending cards, one of them high severity. */
function makeProps(overrides: Partial<ResultsSummaryChipsProps> = {}) {
  const onFilterChange = vi.fn();
  const props: ResultsSummaryChipsProps = {
    activeFilter: "all",
    counts: { all: 3, high: 1, medium: 0, low: 0, accepted: 0, rejected: 0, failed: 0 },
    onFilterChange,
    summaryText: "3 sugerencias",
    ...overrides,
  };
  return { props, onFilterChange };
}

describe("ResultsSummaryChips", () => {
  it("shows the all chip and only the buckets that have cards", () => {
    const view = ResultsSummaryChips(makeProps().props);
    const filters = findElements(view, (element) => element.type === "button").map(
      (chip) => chip.props["data-filter"]
    );

    expect(filters).toEqual(["all", "high"]);
  });

  it("labels the toolbar with the summary, or a generic label without one", () => {
    expect(ResultsSummaryChips(makeProps().props).props["aria-label"]).toBe("3 sugerencias");
    expect(ResultsSummaryChips(makeProps({ summaryText: "" }).props).props["aria-label"]).toBe(
      "Filtrar sugerencias"
    );
  });

  it("marks only the active chip as pressed and gives it the active class", () => {
    const view = ResultsSummaryChips(makeProps({ activeFilter: "high" }).props);
    const all = getByTestId(view, "results-chip-all");
    const high = getByTestId(view, "results-chip-high");

    expect(high.props["aria-pressed"]).toBe(true);
    expect(high.props["data-active"]).toBe("true");
    expect(high.props.className).toContain("chipActive");
    expect(all.props["aria-pressed"]).toBe(false);
    expect(all.props["data-active"]).toBe("false");
    expect(all.props.className).toBe("chip");
  });

  it("asks for the filter of the chip the author clicks", () => {
    const { props, onFilterChange } = makeProps();
    const view = ResultsSummaryChips(props);

    getByTestId(view, "results-chip-high").props.onClick();

    expect(onFilterChange).toHaveBeenCalledWith("high");
  });
});
