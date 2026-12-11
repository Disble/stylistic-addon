import type {
  ApplyFailureReport,
  ReportedApplyFailureReason,
  SuggestionApplicationFailure,
  SuggestionApplicationFailureReason,
} from "../DocumentApplication.types";
import type { IApplyFailureDiagnosticsPort } from "../ports";

/**
 * What the hub is told for a failure reason, or `undefined` when it is not
 * reported. A text the paragraph no longer holds or holds more than once
 * counts as not found; a conflict or a cross-paragraph edit is the document's
 * shape, not a locate failure, so it is not sent.
 */
function toReportedReason(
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

/**
 * Reports the apply failures the hub's log takes, through the diagnostics
 * port, with what the adapter observed when it failed.
 *
 * Fire-and-forget: the reports are not awaited, so diagnostics never delay or
 * change the apply outcome. Skipped when the document has no id, because the
 * hub needs one to file the report.
 */
export function reportApplyFailures(
  port: IApplyFailureDiagnosticsPort,
  documentId: string | undefined,
  failures: readonly SuggestionApplicationFailure[]
): void {
  if (!documentId) {
    return;
  }

  for (const failure of failures) {
    const reason = toReportedReason(failure.reason);
    if (reason === undefined) {
      continue;
    }

    const diagnosis = failure.locateFailure;
    const report: ApplyFailureReport = {
      suggestionId: failure.suggestion.id,
      documentId,
      reason,
      stage: diagnosis?.stage ?? "unknown",
      message: failure.message,
      ...(failure.appliedBefore === undefined ? {} : { appliedBefore: failure.appliedBefore }),
    };
    void port.reportApplyFailure(report);
  }
}
