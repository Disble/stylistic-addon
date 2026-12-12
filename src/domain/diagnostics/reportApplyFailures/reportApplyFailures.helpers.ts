import type {
  ReportedApplyFailureReason,
  SuggestionApplicationFailureReason,
} from "../../DocumentApplication.types";

/**
 * What the hub is told for a failure reason, or `undefined` when it is not
 * reported. A text the paragraph no longer holds or holds more than once
 * counts as not found; a conflict or a cross-paragraph edit is the document's
 * shape, not a locate failure, so it is not sent.
 */
export function toReportedReason(
  reason: SuggestionApplicationFailureReason
): ReportedApplyFailureReason | undefined {
  switch (reason) {
    case "not-found":
    case "ambiguous":
    case "paragraph-changed":
      return "not-found";
    case "covered-by-existing-cc":
    case "command-error":
      return reason;
    case "conflict":
    case "unsupported-paragraph-edit":
      return undefined;
  }
}
