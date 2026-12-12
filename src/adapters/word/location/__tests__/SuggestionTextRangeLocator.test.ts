import { describe, expect, it, vi } from "vitest";
import type { Suggestion } from "../../../../domain/suggestion/Suggestion.types";
import type { TextLocator } from "../../WordTextLocatorContext";
import { SuggestionTextRangeLocator } from "../SuggestionTextRangeLocator";

/** Suggestion the range locator tests search for. */
const suggestion: Suggestion = {
  id: "s1",
  context: "Contexto con texto original.",
  anchor: "texto original",
  suggestedText: "texto sugerido",
  justification: "justification",
  category: "category",
  severity: "medium",
  type: "track-change",
};

describe("SuggestionTextRangeLocator.locateAnchorInContext", () => {
  const context = {} as Word.RequestContext;
  const body = {} as Word.Body;
  const contextRange = { name: "context range" } as unknown as Word.Range;
  const anchorRange = { name: "anchor range" } as unknown as Word.Range;

  it("returns the anchor found inside the context found in the body", async () => {
    const locate = vi.fn<TextLocator["locate"]>(async ({ container }) =>
      container === body ? contextRange : anchorRange
    );

    const result = await new SuggestionTextRangeLocator({ locate }).locateAnchorInContext(
      context,
      body,
      suggestion
    );

    expect(result).toBe(anchorRange);
    expect(locate).toHaveBeenNthCalledWith(1, {
      context,
      container: body,
      searchText: suggestion.context,
    });
    expect(locate).toHaveBeenNthCalledWith(2, {
      context,
      container: contextRange,
      searchText: suggestion.anchor,
    });
  });

  it("returns null without searching the anchor when the context is not in the body", async () => {
    const locate = vi.fn<TextLocator["locate"]>().mockResolvedValue(null);

    const result = await new SuggestionTextRangeLocator({ locate }).locateAnchorInContext(
      context,
      body,
      suggestion
    );

    expect(result).toBeNull();
    expect(locate).toHaveBeenCalledOnce();
  });

  it("returns null when the anchor is not inside the located context", async () => {
    const locate = vi.fn<TextLocator["locate"]>(async ({ container }) =>
      container === body ? contextRange : null
    );

    const result = await new SuggestionTextRangeLocator({ locate }).locateAnchorInContext(
      context,
      body,
      suggestion
    );

    expect(result).toBeNull();
    expect(locate).toHaveBeenCalledTimes(2);
  });
});
