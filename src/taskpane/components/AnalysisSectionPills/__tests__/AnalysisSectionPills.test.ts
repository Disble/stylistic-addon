import { describe, expect, it, vi } from "vitest";
import { findByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisSectionPills.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisSectionPillsStyles: () => styleSlots() };
});

import type { SectionPillView } from "../../../AnalysisWaitingView";
import { AnalysisSectionPills } from "../AnalysisSectionPills";

/** The three pills with Anotando under way. */
const SECTIONS: SectionPillView[] = [
  { section: "reading", label: "Leyendo", status: "done", srPrefix: "Hecho: " },
  { section: "writing", label: "Anotando", status: "active", srPrefix: "Ahora: " },
  { section: "checking", label: "Repasando", status: "pending", srPrefix: "Después: " },
];

describe("AnalysisSectionPills", () => {
  const pills = findByTestId(AnalysisSectionPills({ sections: SECTIONS }), "analysis-section-pill");

  it("lists Leyendo, Anotando and Repasando with their statuses", () => {
    expect(pills.map((pill) => [pill.props["data-section"], pill.props["data-status"]])).toEqual([
      ["reading", "done"],
      ["writing", "active"],
      ["checking", "pending"],
    ]);
  });

  it("highlights only the pill under way", () => {
    expect(pills.map((pill) => pill.props.className.includes("pillActive"))).toEqual([
      false,
      true,
      false,
    ]);
  });

  it("tells a screen reader where each pill stands before its label", () => {
    const [, srPrefix, label] = pills[1].props.children;

    expect(srPrefix.props.children).toBe("Ahora: ");
    expect(label).toBe("Anotando");
  });
});
