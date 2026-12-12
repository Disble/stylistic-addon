import { describe, expect, it, vi } from "vitest";
import { findByTestId, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisProgressHero.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisProgressHeroStyles: () => styleSlots() };
});

import { AnalysisProgressHero } from "../AnalysisProgressHero";
import type { AnalysisProgressHeroProps } from "../AnalysisProgressHero.types";

/** Builds the hero props around a progress payload, with spies for both actions. */
function makeProps(
  progress: Partial<AnalysisProgressHeroProps["progress"]> = {},
  session: Partial<AnalysisProgressHeroProps["progress"]["asyncSession"]> = {}
) {
  const onCancelAnalysis = vi.fn();
  const onRetryAnalysisQuery = vi.fn();
  const props: AnalysisProgressHeroProps = {
    onCancelAnalysis,
    onRetryAnalysisQuery,
    progress: {
      current: 2,
      total: 10,
      message: "Analizando",
      visible: true,
      asyncSession: {
        phase: "idle",
        isSelection: false,
        activeAnalysisId: null,
        retryableAnalysisId: null,
        ...session,
      },
      ...progress,
    },
  };
  return { props, onCancelAnalysis, onRetryAnalysisQuery };
}

describe("AnalysisProgressHero", () => {
  it("renders nothing while the progress is hidden", () => {
    expect(AnalysisProgressHero(makeProps({ visible: false }).props)).toBeNull();
  });

  it("describes the run with its message and a progress bar at the current step", () => {
    const view = AnalysisProgressHero(makeProps().props);
    const bar = getByTestId(view, "analysis-progress-hero-bar");

    expect(view?.props.testId).toBe("analysis-progress-hero");
    expect(view?.props.title).toBe("Analizando tu texto");
    expect(view?.props.message).toBe("Analizando");
    expect(bar.props.value).toBe(2);
    expect(bar.props.max).toBe(10);
  });

  it("caps the bar at the total and treats an unknown total as one step", () => {
    const over = getByTestId(
      AnalysisProgressHero(makeProps({ current: 15, total: 10 }).props),
      "analysis-progress-hero-bar"
    );
    const unknown = getByTestId(
      AnalysisProgressHero(makeProps({ current: 3, total: 0 }).props),
      "analysis-progress-hero-bar"
    );

    expect(over.props.value).toBe(10);
    expect(unknown.props.max).toBe(1);
    expect(unknown.props.value).toBe(1);
  });

  it("offers no action while nothing can be cancelled or retried", () => {
    const view = AnalysisProgressHero(makeProps().props);

    expect(findByTestId(view, "analysis-progress-hero-cancel-button")).toHaveLength(0);
    expect(findByTestId(view, "analysis-progress-hero-retry-query-button")).toHaveLength(0);
  });

  it("offers a secondary Cancelar while polling a known run, and cancels it", () => {
    const { props, onCancelAnalysis, onRetryAnalysisQuery } = makeProps(
      {},
      { phase: "polling", activeAnalysisId: "run-1" }
    );
    const view = AnalysisProgressHero(props);
    const cancel = getByTestId(view, "analysis-progress-hero-cancel-button");

    expect(cancel.props.appearance).toBe("secondary");
    expect(findByTestId(view, "analysis-progress-hero-retry-query-button")).toHaveLength(0);

    cancel.props.onClick();

    expect(onCancelAnalysis).toHaveBeenCalledTimes(1);
    expect(onRetryAnalysisQuery).not.toHaveBeenCalled();
  });

  it("does not offer Cancelar while polling without an active run", () => {
    const view = AnalysisProgressHero(makeProps({}, { phase: "polling" }).props);

    expect(findByTestId(view, "analysis-progress-hero-cancel-button")).toHaveLength(0);
  });

  it("offers Reintentar consulta after a retryable failure, and queries again", () => {
    const { props, onCancelAnalysis, onRetryAnalysisQuery } = makeProps(
      {},
      { phase: "retryable-failure", retryableAnalysisId: "run-1" }
    );
    const view = AnalysisProgressHero(props);

    getByTestId(view, "analysis-progress-hero-retry-query-button").props.onClick();

    expect(onRetryAnalysisQuery).toHaveBeenCalledTimes(1);
    expect(onCancelAnalysis).not.toHaveBeenCalled();
  });

  it("replaces Cancelar with the retry once the run ended retryable, whatever its active id", () => {
    const view = AnalysisProgressHero(
      makeProps(
        {},
        { phase: "retryable-failure", retryableAnalysisId: "run-1", activeAnalysisId: "run-1" }
      ).props
    );

    expect(findByTestId(view, "analysis-progress-hero-cancel-button")).toHaveLength(0);
    expect(findByTestId(view, "analysis-progress-hero-retry-query-button")).toHaveLength(1);
  });
});
