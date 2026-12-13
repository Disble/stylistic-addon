import { describe, expect, it, vi } from "vitest";
import { findByTestId, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisJourney.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisJourneyStyles: () => styleSlots() };
});

import type { JourneyNodeView } from "../../../AnalysisWaitingView";
import { AnalysisJourney } from "../AnalysisJourney";

/** Builds the five nodes, with the given statuses in order. */
function nodes(...statuses: JourneyNodeView["status"][]): JourneyNodeView[] {
  const ids = ["text", "instructions", "correction", "location", "marking"] as const;
  const labels = ["Texto", "Instrucciones", "Corrección", "Ubicación", "Marcado"];
  return ids.map((id, index) => ({
    id,
    label: labels[index],
    status: statuses[index],
    srPrefix: `${statuses[index]}: `,
  }));
}

describe("AnalysisJourney", () => {
  const view = AnalysisJourney({
    nodes: nodes("done", "skipped", "active", "pending", "pending"),
    trackPercent: 53.6,
  });

  it("lists the five nodes in order, each with its status", () => {
    const found = findByTestId(view, "analysis-journey-node");

    expect(found.map((node) => node.props["data-node"])).toEqual([
      "text",
      "instructions",
      "correction",
      "location",
      "marking",
    ]);
    expect(found.map((node) => node.props["data-status"])).toEqual([
      "done",
      "skipped",
      "active",
      "pending",
      "pending",
    ]);
  });

  it("fills the track up to the active node", () => {
    expect(getByTestId(view, "analysis-journey-track-fill").props.style.width).toBe("53.6%");
  });

  it("rings only the active node", () => {
    expect(findByTestId(view, "analysis-journey-ring")).toHaveLength(1);
  });

  it("tells a screen reader where each node stands before its label", () => {
    const labels = findByTestId(view, "analysis-journey-label");

    expect(labels[2].props.children[0].props.children).toBe("active: ");
    expect(labels[2].props.children[1]).toBe("Corrección");
  });

  it("fills done and skipped nodes, and leaves pending ones outlined", () => {
    const circles = findByTestId(view, "analysis-journey-circle").map(
      (circle) => circle.props.className
    );

    expect(circles[0]).toContain("circleDone");
    expect(circles[1]).toContain("circleDone");
    expect(circles[2]).toContain("circleActive");
    expect(circles[3]).toContain("circlePending");
  });
});
