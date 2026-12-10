import { describe, expect, it } from "vitest";
import { makeSuggestion } from "../../__tests__/ApplySuggestionCommandTestHelper";
import { ApplySuggestionMutationPatchBuilder } from "../ApplySuggestionMutationPatchBuilder";

describe("ApplySuggestionMutationPatchBuilder", () => {
  it("classifies delete, insert, and replace tracked-change mutations", () => {
    const builder = new ApplySuggestionMutationPatchBuilder();

    expect(builder.classifyChange(makeSuggestion({ suggestedText: "" }))).toBe("delete");
    expect(
      builder.classifyChange(
        makeSuggestion({ anchor: "", context: "", suggestedText: "nuevo texto" })
      )
    ).toBe("insert");
    expect(builder.classifyChange(makeSuggestion())).toBe("replace");
  });

  it("records the paragraph before the change, and after it only when Word shows a difference", () => {
    const builder = new ApplySuggestionMutationPatchBuilder();

    expect(builder.buildApplyMutationPatch("Antes texto original.")).toEqual({
      originalText: "Antes texto original.",
    });
    expect(
      builder.buildApplyMutationPatch("Antes texto original.", "Antes texto original.")
    ).toEqual({ originalText: "Antes texto original." });
    expect(
      builder.buildApplyMutationPatch("Antes texto original.", "Antes texto sugeridooriginal.")
    ).toEqual({
      originalText: "Antes texto original.",
      observedText: "Antes texto sugeridooriginal.",
    });
  });

  it("stringifies unknown errors without throwing", () => {
    const builder = new ApplySuggestionMutationPatchBuilder();

    expect(builder.stringifyUnknownError(new Error("boom"))).toBe("boom");
    expect(builder.stringifyUnknownError("boom")).toBe("boom");
    expect(builder.stringifyUnknownError({ reason: "boom" })).toBe('{"reason":"boom"}');
  });
});
