import { describe, expect, it } from "vitest";
import { makeSuggestion } from "../../../__tests__/WordAdapterActionTestHelper";
import { TrackChangeSubtypeResolver } from "../TrackChangeSubtypeResolver";

describe("TrackChangeSubtypeResolver", () => {
  const resolver = new TrackChangeSubtypeResolver();

  it("classifies a suggestion without anchor as an insertion", () => {
    expect(resolver.resolve(makeSuggestion({ anchor: "", suggestedText: "nuevo" }))).toEqual({
      subtype: "insert",
    });
  });

  it("classifies an anchor with empty suggested text as delete-only", () => {
    expect(resolver.resolve(makeSuggestion({ anchor: "sobra", suggestedText: "" }))).toEqual({
      subtype: "delete-only",
    });
  });

  it("treats a missing suggested text like an empty one", () => {
    const suggestion = makeSuggestion({ anchor: "sobra" });
    delete (suggestion as { suggestedText?: string }).suggestedText;

    expect(resolver.resolve(suggestion)).toEqual({ subtype: "delete-only" });
  });

  it("classifies markdown bold over the exact anchor as formatting", () => {
    expect(
      resolver.resolve(makeSuggestion({ anchor: "clave", suggestedText: "**clave**" }))
    ).toEqual({
      subtype: "formatting",
      formatting: { kind: "bold", text: "clave" },
    });
  });

  it("classifies markdown italics over the exact anchor as formatting", () => {
    expect(resolver.resolve(makeSuggestion({ anchor: "clave", suggestedText: "*clave*" }))).toEqual(
      {
        subtype: "formatting",
        formatting: { kind: "italic", text: "clave" },
      }
    );
  });

  it("classifies a plain text change as replace", () => {
    expect(resolver.resolve(makeSuggestion({ anchor: "a", suggestedText: "b" }))).toEqual({
      subtype: "replace",
    });
  });

  it("does not format when the markdown text differs from the anchor", () => {
    expect(
      resolver.parseFormattingInstruction(
        makeSuggestion({ anchor: "clave", suggestedText: "**otra**" })
      )
    ).toBeNull();
    expect(
      resolver.parseFormattingInstruction(
        makeSuggestion({ anchor: "clave", suggestedText: "*otra*" })
      )
    ).toBeNull();
  });

  it("does not format an empty markdown pair or a missing suggested text", () => {
    expect(
      resolver.parseFormattingInstruction(makeSuggestion({ anchor: "", suggestedText: "****" }))
    ).toBeNull();
    expect(
      resolver.parseFormattingInstruction(makeSuggestion({ anchor: "", suggestedText: "**" }))
    ).toBeNull();
    const suggestion = makeSuggestion({ anchor: "x" });
    delete (suggestion as { suggestedText?: string }).suggestedText;
    expect(resolver.parseFormattingInstruction(suggestion)).toBeNull();
  });

  it("does not read a mixed star pair as italics", () => {
    expect(
      resolver.parseFormattingInstruction(makeSuggestion({ anchor: "a", suggestedText: "*a**" }))
    ).toBeNull();
    expect(
      resolver.parseFormattingInstruction(makeSuggestion({ anchor: "a", suggestedText: "**a*" }))
    ).toBeNull();
  });
});
