import { describe, expect, it } from "vitest";
import { findOccurrencePosition, splitIntoSearchPieces } from "../ParagraphTargetLocator.helpers";
import { makeSnapshotParagraph, makeTarget } from "./ParagraphTargetLocatorTestHelper";

describe("findOccurrencePosition", () => {
  it("says which occurrence starts at the offset and how many there are", () => {
    const text = "uno dos uno tres uno";

    expect(findOccurrencePosition("uno", text, 0)).toEqual({ index: 0, total: 3 });
    expect(findOccurrencePosition("uno", text, 8)).toEqual({ index: 1, total: 3 });
    expect(findOccurrencePosition("uno", text, 17)).toEqual({ index: 2, total: 3 });
  });

  it("counts occurrences left to right without overlap, as Word's search does", () => {
    expect(findOccurrencePosition("aa", "aaaa", 0)).toEqual({ index: 0, total: 2 });
    expect(findOccurrencePosition("aa", "aaaa", 2)).toEqual({ index: 1, total: 2 });
  });

  it("finds no position when no counted occurrence starts at the offset", () => {
    expect(findOccurrencePosition("aa", "aaaa", 1)).toBeUndefined();
    expect(findOccurrencePosition("uno", "uno dos", 4)).toBeUndefined();
  });

  it("finds no position when the text does not hold the piece", () => {
    expect(findOccurrencePosition("tres", "uno dos", 0)).toBeUndefined();
  });
});

describe("splitIntoSearchPieces", () => {
  const paragraph = (text: string) => makeSnapshotParagraph("p1", `Antes ${text} después`);

  it("searches a target of up to 255 characters as one piece at its own offset", () => {
    const text = "x".repeat(255);
    const target = makeTarget("s1", paragraph(text), text);

    expect(splitIntoSearchPieces(target)).toEqual([{ text, offset: 6 }]);
  });

  it("searches a longer target as its head and its tail, 200 characters each", () => {
    const text = Array.from({ length: 256 }, (_, index) =>
      String.fromCharCode(97 + (index % 26))
    ).join("");
    const target = makeTarget("s1", paragraph(text), text);

    expect(splitIntoSearchPieces(target)).toEqual([
      { text: text.slice(0, 200), offset: 6 },
      { text: text.slice(-200), offset: 6 + 256 - 200 },
    ]);
  });
});
