import { describe, expect, it, vi } from "vitest";
import { getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisErrorState.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisErrorStateStyles: () => styleSlots() };
});

import { AnalysisErrorState } from "../AnalysisErrorState";

/** Renders the error state, returning its element tree and the two retry spies. */
function render(retryKind: "full-retry" | "retry-query") {
  const onRetryAnalysis = vi.fn();
  const onRetryAnalysisQuery = vi.fn();
  const view = AnalysisErrorState({
    error: { message: "Falló", retryKind, visible: true },
    onRetryAnalysis,
    onRetryAnalysisQuery,
  });
  return { view, onRetryAnalysis, onRetryAnalysisQuery };
}

describe("AnalysisErrorState retry button", () => {
  it("resubmits the whole analysis on a full retry", () => {
    const { view, onRetryAnalysis, onRetryAnalysisQuery } = render("full-retry");

    getByTestId(view, "analysis-error-retry-button").props.onClick();

    expect(onRetryAnalysis).toHaveBeenCalledTimes(1);
    expect(onRetryAnalysisQuery).not.toHaveBeenCalled();
  });

  it("only re-queries the known backend run on a retry-query", () => {
    const { view, onRetryAnalysis, onRetryAnalysisQuery } = render("retry-query");

    getByTestId(view, "analysis-error-retry-button").props.onClick();

    expect(onRetryAnalysisQuery).toHaveBeenCalledTimes(1);
    expect(onRetryAnalysis).not.toHaveBeenCalled();
  });
});
