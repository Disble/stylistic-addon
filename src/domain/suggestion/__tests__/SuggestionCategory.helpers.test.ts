import { describe, expect, it } from "vitest";
import { normalizeCategoryKey, tallyMarkedCategories } from "../SuggestionCategory.helpers";

describe("normalizeCategoryKey", () => {
  it("lowercases, trims and strips diacritics", () => {
    expect(normalizeCategoryKey("  Ortografía ")).toBe("ortografia");
    expect(normalizeCategoryKey("Léxico")).toBe("lexico");
  });
});

describe("tallyMarkedCategories", () => {
  it("returns nothing when no suggestion has been marked", () => {
    expect(tallyMarkedCategories([])).toEqual([]);
  });

  it("counts per category in the fixed display order, whatever the marking order", () => {
    const tally = tallyMarkedCategories([
      "ortografia",
      "puntuacion",
      "estilo",
      "gramatica",
      "estilo",
      "lexico",
      "tipografia",
    ]);

    expect(tally).toEqual([
      { key: "estilo", label: "Estilo", count: 2 },
      { key: "puntuacion", label: "Puntuación", count: 1 },
      { key: "lexico", label: "Léxico", count: 1 },
      { key: "gramatica", label: "Gramática", count: 1 },
      { key: "tipografia", label: "Tipografía", count: 1 },
      { key: "ortografia", label: "Ortografía", count: 1 },
    ]);
  });

  it("omits the categories nothing was marked in", () => {
    expect(tallyMarkedCategories(["estilo", "estilo"])).toEqual([
      { key: "estilo", label: "Estilo", count: 2 },
    ]);
  });

  it("groups spellings of one category that differ in case or accents", () => {
    expect(tallyMarkedCategories(["Puntuación", "puntuacion", " PUNTUACION "])).toEqual([
      { key: "puntuacion", label: "Puntuación", count: 3 },
    ]);
  });

  it("puts a category it does not know after the known ones, in first-seen order, with its own label", () => {
    expect(tallyMarkedCategories(["Cohesión", "estilo", "Registro", "cohesión"])).toEqual([
      { key: "estilo", label: "Estilo", count: 1 },
      { key: "cohesion", label: "Cohesión", count: 2 },
      { key: "registro", label: "Registro", count: 1 },
    ]);
  });

  it("ignores a blank category", () => {
    expect(tallyMarkedCategories(["", "  ", "estilo"])).toEqual([
      { key: "estilo", label: "Estilo", count: 1 },
    ]);
  });
});
