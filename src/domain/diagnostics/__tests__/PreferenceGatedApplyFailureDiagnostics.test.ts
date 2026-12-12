import { describe, expect, it, vi } from "vitest";
import type { ApplyFailureReport } from "../../DocumentApplication.types";
import { PreferenceGatedApplyFailureDiagnostics } from "../PreferenceGatedApplyFailureDiagnostics";

/** Failure report fixture sent through the preference gate. */
const REPORT: ApplyFailureReport = {
  suggestionId: "0123456789abcdef",
  documentId: "8f14e45f-ceea-467a-a866-051b5c2b1b1a",
  reason: "not-found",
  stage: "context",
  message: "Anchor no encontrado en el contexto",
};

/** Builds the preference-gated diagnostics port around a spy, reading the given preference. */
function makeGate(readPreference: () => Promise<boolean | undefined>) {
  const inner = { reportApplyFailure: vi.fn().mockResolvedValue(undefined) };
  const preferences = { getApplyFailureReporting: vi.fn(readPreference) };
  return { gate: new PreferenceGatedApplyFailureDiagnostics(inner, preferences), inner };
}

describe("PreferenceGatedApplyFailureDiagnostics", () => {
  it("sends the report when the user never chose, because reporting is on by default", async () => {
    const { gate, inner } = makeGate(async () => undefined);

    await gate.reportApplyFailure(REPORT);

    expect(inner.reportApplyFailure).toHaveBeenCalledWith(REPORT);
  });

  it("sends the report when the user turned reporting on", async () => {
    const { gate, inner } = makeGate(async () => true);

    await gate.reportApplyFailure(REPORT);

    expect(inner.reportApplyFailure).toHaveBeenCalledWith(REPORT);
  });

  it("sends nothing when the user turned reporting off", async () => {
    const { gate, inner } = makeGate(async () => false);

    await gate.reportApplyFailure(REPORT);

    expect(inner.reportApplyFailure).not.toHaveBeenCalled();
  });

  it("sends nothing, and does not throw, when the preference cannot be read", async () => {
    const { gate, inner } = makeGate(async () => {
      throw new Error(
        "Tu versión de Office no soporta persistencia de preferencias para Stylistic."
      );
    });

    await expect(gate.reportApplyFailure(REPORT)).resolves.toBeUndefined();
    expect(inner.reportApplyFailure).not.toHaveBeenCalled();
  });

  it("reads the preference for every report, so a change applies without reloading", async () => {
    const answers = [true, false];
    const { gate, inner } = makeGate(async () => answers.shift());

    await gate.reportApplyFailure(REPORT);
    await gate.reportApplyFailure({ ...REPORT, suggestionId: "fedcba9876543210" });

    expect(inner.reportApplyFailure).toHaveBeenCalledTimes(1);
    expect(inner.reportApplyFailure).toHaveBeenCalledWith(REPORT);
  });
});
