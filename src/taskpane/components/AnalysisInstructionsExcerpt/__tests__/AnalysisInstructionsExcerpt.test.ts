import { describe, expect, it, vi } from "vitest";
import { getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisInstructionsExcerpt.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisInstructionsExcerptStyles: () => styleSlots() };
});

import { AnalysisInstructionsExcerpt } from "../AnalysisInstructionsExcerpt";

describe("AnalysisInstructionsExcerpt", () => {
  const view = AnalysisInstructionsExcerpt({ text: "Respeta los regionalismos." });

  it("captions the excerpt as the user's correction instructions", () => {
    expect(getByTestId(view, "analysis-instructions-caption").props.children).toBe(
      "Tus instrucciones de corrección"
    );
  });

  it("quotes the instructions between angle quotes", () => {
    expect(getByTestId(view, "analysis-instructions-quote").props.children).toEqual([
      "«",
      "Respeta los regionalismos.",
      "»",
    ]);
  });

  it("clamps the quote through its style slot", () => {
    expect(getByTestId(view, "analysis-instructions-quote").props.className).toBe("quote");
  });
});
