import { describe, expect, it } from "vitest";
import { UserCorrectionPreferencesError } from "../../../../domain/user-preferences/UserCorrectionPreferencesError";
import {
  SETTINGS_SAVE_GENERIC_ERROR_MESSAGE,
  SETTINGS_SAVE_INVALID_REQUEST_MESSAGE,
  SETTINGS_SAVE_NETWORK_ERROR_MESSAGE,
} from "../SettingsView.constants";
import {
  correctionInstructionsToDraft,
  describeSaveError,
  isSettingsDraftDirty,
  normalizeCorrectionInstructions,
} from "../SettingsView.helpers";
import type { SettingsDraft } from "../SettingsView.types";

/** Saved settings draft the dirty-state cases compare against. */
const SAVED: SettingsDraft = {
  correctionInstructions: "Vigila X.",
  analysisProfile: "general",
  reportApplyFailures: true,
  insertWordComments: true,
};

describe("isSettingsDraftDirty", () => {
  it("is clean when every value matches what is saved", () => {
    expect(isSettingsDraftDirty({ ...SAVED }, SAVED)).toBe(false);
  });

  it("is dirty when only the apply-failure reporting switch changed", () => {
    expect(isSettingsDraftDirty({ ...SAVED, reportApplyFailures: false }, SAVED)).toBe(true);
  });

  it("is dirty when only the Word comments switch changed", () => {
    expect(isSettingsDraftDirty({ ...SAVED, insertWordComments: false }, SAVED)).toBe(true);
  });

  it("is dirty when only the analysis profile changed", () => {
    expect(isSettingsDraftDirty({ ...SAVED, analysisProfile: "ensayo-academico" }, SAVED)).toBe(
      true
    );
  });

  it("is dirty when only the correction instructions changed", () => {
    expect(isSettingsDraftDirty({ ...SAVED, correctionInstructions: null }, SAVED)).toBe(true);
  });
});

describe("normalizeCorrectionInstructions", () => {
  it("returns null for an empty string", () => {
    expect(normalizeCorrectionInstructions("")).toBeNull();
  });

  it("returns null for a whitespace-only value", () => {
    expect(normalizeCorrectionInstructions("   \n\t ")).toBeNull();
  });

  it("trims surrounding whitespace from a real value", () => {
    expect(normalizeCorrectionInstructions("  hola  ")).toBe("hola");
  });

  it("preserves internal whitespace as-is", () => {
    expect(normalizeCorrectionInstructions(" línea 1\nlínea 2 ")).toBe("línea 1\nlínea 2");
  });
});

describe("correctionInstructionsToDraft", () => {
  it("collapses null to an empty string for the controlled textarea", () => {
    expect(correctionInstructionsToDraft(null)).toBe("");
  });

  it("returns the persisted string unchanged", () => {
    expect(correctionInstructionsToDraft("Vigilá X.")).toBe("Vigilá X.");
  });
});

describe("describeSaveError", () => {
  it("maps unauthenticated to the hub token message, not a sign-in prompt", () => {
    const error = new UserCorrectionPreferencesError("unauthenticated");
    expect(describeSaveError(error)).toBe(
      "Stylistic Hub rechazó el token de este panel. Ábrelo de nuevo desde el hub."
    );
  });

  it("maps invalid-request to the validation message", () => {
    const error = new UserCorrectionPreferencesError("invalid-request");
    expect(describeSaveError(error)).toBe(SETTINGS_SAVE_INVALID_REQUEST_MESSAGE);
  });

  it("maps network errors to the connection message", () => {
    const error = new UserCorrectionPreferencesError("network");
    expect(describeSaveError(error)).toBe(SETTINGS_SAVE_NETWORK_ERROR_MESSAGE);
  });

  it("falls back to the generic message for unknown reasons", () => {
    const error = new UserCorrectionPreferencesError("unknown");
    expect(describeSaveError(error)).toBe(SETTINGS_SAVE_GENERIC_ERROR_MESSAGE);
  });

  it("falls back to the generic message for unrelated error types", () => {
    expect(describeSaveError(new Error("anything"))).toBe(SETTINGS_SAVE_GENERIC_ERROR_MESSAGE);
  });
});
