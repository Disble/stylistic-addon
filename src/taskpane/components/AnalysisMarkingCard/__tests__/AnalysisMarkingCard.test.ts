import { describe, expect, it, vi } from "vitest";
import { findByTestId, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisMarkingCard.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisMarkingCardStyles: () => styleSlots() };
});

import type { MarkingCardView } from "../../../AnalysisWaitingView";
import { AnalysisMarkingCard } from "../AnalysisMarkingCard";

/** A tracked change being marked. */
const CHANGE: MarkingCardView = {
  id: "s1",
  category: "Estilo",
  kind: "Cambio con control de cambios",
  isComment: false,
  anchor: "empezó a caminar lentamente",
  suggestedText: "caminó despacio",
  justification: "Más directo.",
};

/** A comment-only suggestion being marked. */
const COMMENT: MarkingCardView = {
  ...CHANGE,
  id: "s2",
  kind: "Comentario al margen",
  isComment: true,
  suggestedText: "",
};

describe("AnalysisMarkingCard", () => {
  it("shows the category, the kind and the justification", () => {
    const view = AnalysisMarkingCard({ card: CHANGE, tally: "En tu documento: Estilo 1" });

    expect(getByTestId(view, "analysis-marking-category").props.children).toBe("Estilo");
    expect(getByTestId(view, "analysis-marking-kind").props.children).toBe(
      "Cambio con control de cambios"
    );
    expect(getByTestId(view, "analysis-marking-why").props.children).toBe("Más directo.");
  });

  it("strikes the anchor through and shows the replacement for a tracked change", () => {
    const view = AnalysisMarkingCard({ card: CHANGE, tally: "x" });

    expect(getByTestId(view, "analysis-marking-deleted").type).toBe("del");
    expect(getByTestId(view, "analysis-marking-deleted").props.children).toBe(
      "empezó a caminar lentamente"
    );
    expect(getByTestId(view, "analysis-marking-inserted").type).toBe("ins");
    expect(getByTestId(view, "analysis-marking-inserted").props.children).toBe("caminó despacio");
    expect(findByTestId(view, "analysis-marking-highlighted")).toHaveLength(0);
  });

  it("shows only the struck anchor when the change deletes text", () => {
    const view = AnalysisMarkingCard({ card: { ...CHANGE, suggestedText: "" }, tally: "x" });

    expect(findByTestId(view, "analysis-marking-deleted")).toHaveLength(1);
    expect(findByTestId(view, "analysis-marking-inserted")).toHaveLength(0);
  });

  it("highlights the anchor for a comment-only suggestion", () => {
    const view = AnalysisMarkingCard({ card: COMMENT, tally: "x" });

    expect(getByTestId(view, "analysis-marking-highlighted").type).toBe("mark");
    expect(getByTestId(view, "analysis-marking-highlighted").props.children).toBe(
      "empezó a caminar lentamente"
    );
    expect(findByTestId(view, "analysis-marking-deleted")).toHaveLength(0);
    expect(findByTestId(view, "analysis-marking-inserted")).toHaveLength(0);
  });

  it("shows the tally under the card", () => {
    const view = AnalysisMarkingCard({
      card: CHANGE,
      tally: "En tu documento: Estilo 2 · Puntuación 1",
    });

    expect(getByTestId(view, "analysis-marking-tally").props.children).toBe(
      "En tu documento: Estilo 2 · Puntuación 1"
    );
  });

  it("turns the card over for each suggestion, replaying its entrance", () => {
    const keyOf = (card: MarkingCardView) =>
      getByTestId(AnalysisMarkingCard({ card, tally: "x" }), "analysis-marking-card").key;

    expect(keyOf(CHANGE)).toBe("s1");
    expect(keyOf(COMMENT)).toBe("s2");
  });
});
