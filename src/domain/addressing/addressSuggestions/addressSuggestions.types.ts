/** A half-open span `[start, end)` of a text. */
export interface TextSpan {
  start: number;
  end: number;
}

/** Why a suggestion's anchor could not be turned into one span of the text. */
export interface SpanRefusal {
  reason: "command-error" | "not-found" | "ambiguous" | "unsupported-paragraph-edit";
  message: string;
  stage?: "context" | "anchor";
}
