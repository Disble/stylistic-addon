import { describe, expect, it, vi } from "vitest";
import type {
  SuggestionApplicationFailure,
  SuggestionApplicationFailureReason,
} from "../../../DocumentApplication.types";
import type { Suggestion } from "../../../suggestion/Suggestion.types";
import { reportApplyFailures } from "../reportApplyFailures";

/** Document id fixture shared by every report in this suite. */
const DOCUMENT_ID = "8f14e45f-ceea-467a-a866-051b5c2b1b1a";

/** Builds an apply failure fixture for the given reason. */
function failure(
  reason: SuggestionApplicationFailureReason,
  overrides: Partial<SuggestionApplicationFailure> = {}
): SuggestionApplicationFailure {
  return {
    suggestion: { id: `s-${reason}` } as Suggestion,
    reason,
    message: `message of ${reason}`,
    ...overrides,
  };
}

/** Runs the reporter over the failures and returns the reasons sent to the port. */
function reportedReasons(failures: SuggestionApplicationFailure[]) {
  const port = { reportApplyFailure: vi.fn().mockResolvedValue(undefined) };
  reportApplyFailures(port, DOCUMENT_ID, failures);
  return port.reportApplyFailure.mock.calls.map(([report]) => report);
}

describe("reportApplyFailures", () => {
  it.each(["not-found", "ambiguous", "paragraph-changed"] as const)(
    "reports a %s failure to the hub as not-found, keeping its own message",
    (reason) => {
      const [report] = reportedReasons([failure(reason)]);

      expect(report).toMatchObject({
        suggestionId: `s-${reason}`,
        documentId: DOCUMENT_ID,
        reason: "not-found",
        message: `message of ${reason}`,
      });
    }
  );

  it.each(["conflict", "unsupported-paragraph-edit"] as const)(
    "does not report a %s failure",
    (reason) => {
      expect(reportedReasons([failure(reason)])).toEqual([]);
    }
  );

  it.each(["covered-by-existing-cc", "command-error"] as const)(
    "still reports a %s failure with its own reason",
    (reason) => {
      const [report] = reportedReasons([failure(reason)]);

      expect(report).toMatchObject({ reason, stage: "unknown", message: `message of ${reason}` });
    }
  );

  it("sends the stage and the earlier applied ids of the failure", () => {
    const [report] = reportedReasons([
      failure("not-found", {
        locateFailure: { stage: "anchor" },
        appliedBefore: ["a", "b"],
      }),
    ]);

    expect(report).toEqual({
      suggestionId: "s-not-found",
      documentId: DOCUMENT_ID,
      reason: "not-found",
      stage: "anchor",
      message: "message of not-found",
      appliedBefore: ["a", "b"],
    });
  });

  it("reports nothing when the document has no id", () => {
    const port = { reportApplyFailure: vi.fn() };

    reportApplyFailures(port, undefined, [failure("not-found")]);

    expect(port.reportApplyFailure).not.toHaveBeenCalled();
  });
});
