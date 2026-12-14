import { describe, expect, it, vi } from "vitest";
import { findByTestId, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisJourney.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisJourneyStyles: () => styleSlots() };
});

import type { JourneyNodeView } from "../../../AnalysisWaitingView";
import { AnalysisJourney } from "../AnalysisJourney";

/** Builds the six nodes, with the given statuses in order. */
function nodes(...statuses: JourneyNodeView["status"][]): JourneyNodeView[] {
  const ids = ["text", "checks", "instructions", "correction", "location", "marking"] as const;
  const labels = ["Texto", "Revisión", "Instrucciones", "Corrección", "Ubicación", "Marcado"];
  return ids.map((id, index) => ({
    id,
    label: labels[index],
    status: statuses[index],
    srPrefix: `${statuses[index]}: `,
  }));
}

describe("AnalysisJourney", () => {
  const view = AnalysisJourney({
    nodes: nodes("done", "done", "skipped", "active", "pending", "pending"),
    trackPercent: 60,
  });

  it("lists the six nodes in order, each with its status", () => {
    const found = findByTestId(view, "analysis-journey-node");

    expect(found.map((node) => node.props["data-node"])).toEqual([
      "text",
      "checks",
      "instructions",
      "correction",
      "location",
      "marking",
    ]);
    expect(found.map((node) => node.props["data-status"])).toEqual([
      "done",
      "done",
      "skipped",
      "active",
      "pending",
      "pending",
    ]);
  });

  it("fills the track up to the active node", () => {
    expect(getByTestId(view, "analysis-journey-track-fill").props.style.width).toBe("60%");
  });

  it("rings only the active node", () => {
    expect(findByTestId(view, "analysis-journey-ring")).toHaveLength(1);
  });

  it("tells a screen reader where each node stands before its label", () => {
    const labels = findByTestId(view, "analysis-journey-label");

    expect(labels[3].props.children[0].props.children).toBe("active: ");
    expect(labels[3].props.children[1]).toBe("Corrección");
  });

  it("shows only the active label and leaves the others to screen readers", () => {
    const classes = findByTestId(view, "analysis-journey-label").map(
      (label) => label.props.className
    );

    expect(classes[3]).not.toContain("srOnly");
    expect(classes.filter((name) => name.includes("srOnly"))).toHaveLength(5);
  });

  it("fills done and skipped nodes, and leaves pending ones outlined", () => {
    const circles = findByTestId(view, "analysis-journey-circle").map(
      (circle) => circle.props.className
    );

    expect(circles[0]).toContain("circleDone");
    expect(circles[2]).toContain("circleDone");
    expect(circles[3]).toContain("circleActive");
    expect(circles[4]).toContain("circlePending");
  });
});
