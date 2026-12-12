import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { makeSuggestion } from "../../../ApplySuggestionCommand/__tests__/ApplySuggestionCommandTestHelper";
import { ApplySuggestionReplaceRangeResolver } from "../ApplySuggestionReplaceRangeResolver";

/** Builds a fake range whose reviewed text reads the given current and original sides. */
function makeRange(current: string, original: string) {
  return {
    text: current,
    load: vi.fn(),
    getReviewedText: vi.fn((version: "Current" | "Original") => ({
      value: version === "Current" ? current : original,
    })),
  };
}

/** Fake request context whose syncs always succeed. */
const CONTEXT = { sync: vi.fn().mockResolvedValue(undefined) } as unknown as Word.RequestContext;

describe("ApplySuggestionReplaceRangeResolver", () => {
  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("returns the mutation range when it holds exactly the suggested text and no original side", async () => {
    const resolver = new ApplySuggestionReplaceRangeResolver(makeSuggestion(), "s1");
    const range = makeRange("texto sugerido", "");

    await expect(
      resolver.resolveReplaceAnnotationRange(CONTEXT, range as unknown as Word.Range)
    ).resolves.toBe(range);
  });

  it("returns null and warns when the range still holds part of the original text", async () => {
    const resolver = new ApplySuggestionReplaceRangeResolver(makeSuggestion(), "s1");
    const range = makeRange("texto sugerido", "texto original");

    await expect(
      resolver.resolveReplaceAnnotationRange(CONTEXT, range as unknown as Word.Range)
    ).resolves.toBeNull();
    expect(console.warn).toHaveBeenCalled();
  });

  it("expects an empty current side when the suggestion has no suggested text", async () => {
    const suggestion = makeSuggestion();
    delete (suggestion as { suggestedText?: string }).suggestedText;
    const resolver = new ApplySuggestionReplaceRangeResolver(suggestion, "s1");
    const range = makeRange("", "");

    await expect(
      resolver.resolveReplaceAnnotationRange(CONTEXT, range as unknown as Word.Range)
    ).resolves.toBe(range);
  });
});
