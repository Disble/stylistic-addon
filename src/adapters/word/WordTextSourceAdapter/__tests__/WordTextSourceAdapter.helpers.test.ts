import { describe, expect, it } from "vitest";
import {
  isHeadingStyle,
  shouldPrefixIndent,
  stripParagraphMark,
} from "../WordTextSourceAdapter.helpers";

describe("WordTextSourceAdapter helpers", () => {
  describe("isHeadingStyle", () => {
    it.each([
      ["Title", true],
      ["Heading1", true],
      ["Heading12", true],
      ["Normal", false],
      ["Heading", false],
      [undefined, false],
    ])("classifies the built-in style %s as heading=%s", (style, expected) => {
      expect(isHeadingStyle(style)).toBe(expected);
    });
  });

  describe("shouldPrefixIndent", () => {
    it.each([
      ["a first-line indent", { firstLineIndent: 10 }, true],
      ["a left indent", { leftIndent: 10 }, true],
      ["both indents", { firstLineIndent: 10, leftIndent: 10 }, true],
      ["no indent values", {}, false],
      ["zero indents", { firstLineIndent: 0, leftIndent: 0 }, false],
      ["a hanging (negative) first-line indent only", { firstLineIndent: -10 }, false],
      ["a heading, even when indented", { styleBuiltIn: "Heading1", leftIndent: 10 }, false],
    ])("%s gives indented=%s", (_case, paragraph, expected) => {
      expect(shouldPrefixIndent(paragraph)).toBe(expected);
    });
  });

  describe("stripParagraphMark", () => {
    it("removes the trailing paragraph mark", () => {
      expect(stripParagraphMark("Hola\r")).toBe("Hola");
    });

    it("leaves a reading without the mark as it is", () => {
      expect(stripParagraphMark("Hola")).toBe("Hola");
    });
  });
});
