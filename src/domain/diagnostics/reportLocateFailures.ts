import type {
  LocateFailureReport,
  SuggestionApplicationFailure,
} from "../DocumentApplication.types";
import type { ILocateFailureDiagnosticsPort } from "../ports";

/**
 * Reports every `not-found` apply failure through the diagnostics port.
 *
 * Fire-and-forget: the reports are not awaited, so diagnostics never delay or
 * change the apply outcome. Skipped when the document has no id, because the
 * hub needs one to file the report.
 */
export function reportLocateFailures(
  port: ILocateFailureDiagnosticsPort,
  documentId: string | undefined,
  failures: readonly SuggestionApplicationFailure[]
): void {
  if (!documentId) {
    return;
  }

  for (const failure of failures) {
    if (failure.reason !== "not-found") {
      continue;
    }

    const report: LocateFailureReport = {
      suggestionId: failure.suggestion.id,
      documentId,
      stage: failure.locateFailure?.stage ?? "unknown",
      message: failure.message,
      ...(failure.locateFailure?.observedText === undefined
        ? {}
        : { observedText: failure.locateFailure.observedText }),
    };
    void port.reportLocateFailure(report);
  }
}
