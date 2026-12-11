import type { Suggestion } from "../suggestion/Suggestion.types";
import {
  AMBIGUOUS_MESSAGE,
  EMPTY_ANCHOR_MESSAGE,
  NOT_FOUND_MESSAGE,
  UNSUPPORTED_PARAGRAPH_EDIT_MESSAGE,
} from "./addressSuggestions.constants";
import type { SpanRefusal, TextSpan } from "./addressSuggestions.types";

/** Start offsets of every occurrence of `needle` in `haystack`. */
export function occurrences(needle: string, haystack: string): number[] {
  const starts: number[] = [];
  if (needle.length === 0) {
    return starts;
  }

  let index = haystack.indexOf(needle);
  while (index >= 0) {
    starts.push(index);
    index = haystack.indexOf(needle, index + 1);
  }
  return starts;
}

/** Removes whitespace only, keeping the original index of each kept character. */
function withoutWhitespace(text: string): { text: string; indices: number[] } {
  const indices: number[] = [];
  let stripped = "";
  for (let index = 0; index < text.length; index += 1) {
    if (/\s/.test(text[index])) {
      continue;
    }
    stripped += text[index];
    indices.push(index);
  }
  return { text: stripped, indices };
}

/**
 * Finds `needle` in `haystack` exactly, or else ignoring whitespace, and
 * returns every match as a span of `haystack`.
 */
export function locateText(needle: string, haystack: string): TextSpan[] {
  const exact = occurrences(needle, haystack);
  if (exact.length > 0) {
    return exact.map((start) => ({ start, end: start + needle.length }));
  }

  const strippedNeedle = withoutWhitespace(needle).text;
  const strippedHaystack = withoutWhitespace(haystack);
  return occurrences(strippedNeedle, strippedHaystack.text).map((start) => ({
    start: strippedHaystack.indices[start],
    end: strippedHaystack.indices[start + strippedNeedle.length - 1] + 1,
  }));
}

/** Whether two spans share at least one character. */
export function intersects(left: TextSpan, right: TextSpan): boolean {
  return left.start < right.end && right.start < left.end;
}

/** Whether `inner` lies entirely within `outer`. */
export function contains(outer: TextSpan, inner: TextSpan): boolean {
  return outer.start <= inner.start && inner.end <= outer.end;
}

/**
 * Rules 1 to 4 of addressing: the one span of `text` the suggestion's anchor
 * names inside its context, or the reason it cannot be placed.
 */
export function findAnchorSpan(suggestion: Suggestion, text: string): TextSpan | SpanRefusal {
  if (suggestion.anchor.length === 0) {
    return { reason: "command-error", message: EMPTY_ANCHOR_MESSAGE };
  }
  if (suggestion.type === "track-change" && /[\n\r]/.test(suggestion.suggestedText ?? "")) {
    return {
      reason: "unsupported-paragraph-edit",
      message: UNSUPPORTED_PARAGRAPH_EDIT_MESSAGE,
    };
  }

  const contexts = locateText(suggestion.context, text);
  if (contexts.length !== 1) {
    return contexts.length === 0
      ? { reason: "not-found", message: NOT_FOUND_MESSAGE, stage: "context" }
      : { reason: "ambiguous", message: AMBIGUOUS_MESSAGE };
  }

  const { start } = contexts[0];
  const anchors = locateText(suggestion.anchor, text.slice(start, contexts[0].end));
  if (anchors.length !== 1) {
    return anchors.length === 0
      ? { reason: "not-found", message: NOT_FOUND_MESSAGE, stage: "anchor" }
      : { reason: "ambiguous", message: AMBIGUOUS_MESSAGE };
  }

  return { start: start + anchors[0].start, end: start + anchors[0].end };
}
