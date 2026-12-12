import type { IndentedParagraph } from "./WordTextSourceAdapter.types";

/** Returns whether the Word built-in style should be treated as a heading. */
export function isHeadingStyle(styleBuiltIn?: string): boolean {
  return styleBuiltIn === "Title" || /^Heading\d+$/.test(styleBuiltIn ?? "");
}

/** Returns whether the analysis text marks the paragraph's indentation with a tab. */
export function shouldPrefixIndent(paragraph: IndentedParagraph): boolean {
  if (isHeadingStyle(paragraph.styleBuiltIn)) {
    return false;
  }

  return (paragraph.firstLineIndent ?? 0) > 0 || (paragraph.leftIndent ?? 0) > 0;
}

/**
 * Removes the paragraph mark Word appends to the reviewed reading of a
 * paragraph; its `text` does not carry it.
 */
export function stripParagraphMark(reading: string): string {
  return reading.endsWith("\r") ? reading.slice(0, -1) : reading;
}
