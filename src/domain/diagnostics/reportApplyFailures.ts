import type {
  ApplyFailureReport,
  SuggestionApplicationFailure,
} from "../DocumentApplication.types";
import type { IApplyFailureDiagnosticsPort } from "../ports";

/**
 * Reports every apply failure, whatever its reason, through the diagnostics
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
    const diagnosis = failure.locateFailure;
    const report: ApplyFailureReport = {
      suggestionId: failure.suggestion.id,
      documentId,
      reason: failure.reason,
      stage: diagnosis?.stage ?? "unknown",
      message: failure.message,
      ...(diagnosis?.observedText === undefined ? {} : { observedText: diagnosis.observedText }),
      ...(diagnosis?.rebasedContext === undefined
        ? {}
        : { rebasedContext: diagnosis.rebasedContext }),
      ...(diagnosis?.observedTextUnavailable === undefined
        ? {}
        : { observedTextUnavailable: diagnosis.observedTextUnavailable }),
      ...(failure.appliedBefore === undefined ? {} : { appliedBefore: failure.appliedBefore }),
    };
    void port.reportApplyFailure(report);
  }
}
