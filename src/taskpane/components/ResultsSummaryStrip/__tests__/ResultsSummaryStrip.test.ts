import { describe, expect, it, vi } from "vitest";
import { getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../ResultsSummaryStrip.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useResultsSummaryStripStyles: () => styleSlots() };
});

import { buildResultsStripCopy } from "../ResultsSummaryStrip.helpers";
import { ResultsSummaryStrip } from "../ResultsSummaryStrip";

describe("buildResultsStripCopy", () => {
  it("counts the marked changes, in singular and plural", () => {
    expect(buildResultsStripCopy(1, "pending").title).toBe("1 cambio marcado en tu documento");
    expect(buildResultsStripCopy(20, "pending").title).toBe("20 cambios marcados en tu documento");
  });

  it("says the profile updates in the background while it is pending", () => {
    expect(buildResultsStripCopy(2, "pending").note).toBe(
      "Revísalos aquí o con el control de cambios de Word. Tu perfil de estilo se actualiza en segundo plano."
    );
  });

  it("says the profile is up to date once it was updated or left unchanged", () => {
    const upToDate =
      "Revísalos aquí o con el control de cambios de Word. Tu perfil de estilo ya está al día.";

    expect(buildResultsStripCopy(2, "updated").note).toBe(upToDate);
    expect(buildResultsStripCopy(2, "unchanged").note).toBe(upToDate);
  });

  it("says nothing of the profile when the hub did not report it or failed", () => {
    const plain = "Revísalos aquí o con el control de cambios de Word.";

    expect(buildResultsStripCopy(2, undefined).note).toBe(plain);
    expect(buildResultsStripCopy(2, "failed").note).toBe(plain);
  });
});

describe("ResultsSummaryStrip", () => {
  it("shows the title and the note, as a status that is not shouted twice", () => {
    const view = ResultsSummaryStrip({ markedCount: 3, profile: "pending", isFolding: false });

    expect(getByTestId(view, "results-summary-strip").props.role).toBe("status");
    expect(getByTestId(view, "results-summary-strip-title").props.children).toBe(
      "3 cambios marcados en tu documento"
    );
    expect(getByTestId(view, "results-summary-strip-note").props.children).toContain(
      "se actualiza en segundo plano"
    );
  });

  it("folds away through its style slot once it is leaving", () => {
    const staying = ResultsSummaryStrip({ markedCount: 1, profile: undefined, isFolding: false });
    const leaving = ResultsSummaryStrip({ markedCount: 1, profile: undefined, isFolding: true });

    expect(getByTestId(staying, "results-summary-strip").props.className).toBe("root");
    expect(getByTestId(leaving, "results-summary-strip").props.className).toBe("root folding");
  });
});
