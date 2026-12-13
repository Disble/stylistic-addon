import { describe, expect, it, vi } from "vitest";
import { findByTestId, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisCategoryPills.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisCategoryPillsStyles: () => styleSlots() };
});

import type { CategoryPillView } from "../../../AnalysisWaitingView";
import { AnalysisCategoryPills } from "../AnalysisCategoryPills";

/** Four pills: one in focus, one just spotted, one already seen, one untouched. */
const CATEGORIES: CategoryPillView[] = [
  { key: "estilo", label: "Estilo", tone: "focus" },
  { key: "puntuacion", label: "Puntuación", tone: "lit" },
  { key: "lexico", label: "Léxico", tone: "seen" },
  { key: "gramatica", label: "Gramática", tone: "idle" },
];

describe("AnalysisCategoryPills", () => {
  const view = AnalysisCategoryPills({ categories: CATEGORIES });

  it("is decoration: hidden from screen readers, never a count", () => {
    expect(getByTestId(view, "analysis-category-pills").props["aria-hidden"]).toBe("true");
  });

  it("lists each category with its tone", () => {
    const pills = findByTestId(view, "analysis-category-pill");

    expect(pills.map((pill) => [pill.props.children, pill.props["data-tone"]])).toEqual([
      ["Estilo", "focus"],
      ["Puntuación", "lit"],
      ["Léxico", "seen"],
      ["Gramática", "idle"],
    ]);
  });

  it("styles each tone apart", () => {
    const classes = findByTestId(view, "analysis-category-pill").map(
      (pill) => pill.props.className
    );

    expect(classes[0]).toContain("pillFocus");
    expect(classes[1]).toContain("pillLit");
    expect(classes[2]).toContain("pillSeen");
    expect(classes[3]).not.toMatch(/pillFocus|pillLit|pillSeen/);
  });
});
