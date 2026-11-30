import type { ApplyFailureReport } from "../DocumentApplication.types";
import type { IApplyFailureDiagnosticsPort, IUserPreferencesPort } from "../ports";

/**
 * Whether apply failures are reported for a stored choice: on unless the user
 * turned it off.
 */
export function isApplyFailureReportingEnabled(stored: boolean | undefined): boolean {
  return stored ?? true;
}

/**
 * Decorator that forwards an apply-failure report only while the user allows
 * it. The choice is read for every report, so a change in the settings applies
 * without reloading the task pane. A choice that cannot be read sends nothing:
 * a lost report is cheaper than ignoring a user who turned reporting off.
 */
export class PreferenceGatedApplyFailureDiagnostics implements IApplyFailureDiagnosticsPort {
  constructor(
    private readonly inner: IApplyFailureDiagnosticsPort,
    private readonly preferences: Pick<IUserPreferencesPort, "getApplyFailureReporting">
  ) {}

  async reportApplyFailure(report: ApplyFailureReport): Promise<void> {
    let stored: boolean | undefined;
    try {
      stored = await this.preferences.getApplyFailureReporting();
    } catch {
      return;
    }

    if (isApplyFailureReportingEnabled(stored)) {
      await this.inner.reportApplyFailure(report);
    }
  }
}
