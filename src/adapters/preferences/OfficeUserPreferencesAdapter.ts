/* global OfficeRuntime */

import type { IUserPreferencesPort } from "../../domain/ports";
import type { AnalysisProfileId } from "../../domain/Profile.types";
import {
  ANALYSIS_PROFILE_STORAGE_KEY,
  APPLY_FAILURE_REPORTING_STORAGE_KEY,
  WORD_COMMENTS_STORAGE_KEY,
} from "../../infrastructure/config";

/**
 * Persists user-level preferences using OfficeRuntime.storage.
 *
 * OfficeRuntime.storage is per-user and cross-document, which matches the
 * semantics of "user preference" exactly — the chosen analysis profile follows
 * the user across files, not the document. There is intentionally no
 * localStorage fallback: hosts that cannot provide global add-in storage must
 * surface a controlled unsupported state, not silently weaken persistence.
 */
export class OfficeUserPreferencesAdapter implements IUserPreferencesPort {
  /** Reads the raw persisted analysis-profile id, returning undefined when absent or empty. */
  async getAnalysisProfile(): Promise<string | undefined> {
    const raw = await this.getStorage().getItem(ANALYSIS_PROFILE_STORAGE_KEY);
    if (typeof raw !== "string" || raw.length === 0) {
      return undefined;
    }
    return raw;
  }

  /** Persists a validated analysis-profile id under the dedicated storage key. */
  async setAnalysisProfile(value: AnalysisProfileId): Promise<void> {
    await this.getStorage().setItem(ANALYSIS_PROFILE_STORAGE_KEY, value);
  }

  /** Reads the stored reporting choice; `undefined` when absent or not `on` / `off`. */
  async getApplyFailureReporting(): Promise<boolean | undefined> {
    return this.getSwitch(APPLY_FAILURE_REPORTING_STORAGE_KEY);
  }

  /** Persists the reporting choice as `on` or `off`. */
  async setApplyFailureReporting(enabled: boolean): Promise<void> {
    await this.setSwitch(APPLY_FAILURE_REPORTING_STORAGE_KEY, enabled);
  }

  /** Reads the stored Word comments choice; `undefined` when absent or not `on` / `off`. */
  async getWordComments(): Promise<boolean | undefined> {
    return this.getSwitch(WORD_COMMENTS_STORAGE_KEY);
  }

  /** Persists the Word comments choice as `on` or `off`. */
  async setWordComments(enabled: boolean): Promise<void> {
    await this.setSwitch(WORD_COMMENTS_STORAGE_KEY, enabled);
  }

  private async getSwitch(key: string): Promise<boolean | undefined> {
    const raw = await this.getStorage().getItem(key);
    if (raw === "on") return true;
    if (raw === "off") return false;
    return undefined;
  }

  private async setSwitch(key: string, enabled: boolean): Promise<void> {
    await this.getStorage().setItem(key, enabled ? "on" : "off");
  }

  private getStorage(): OfficeRuntime.Storage {
    const storage = globalThis.OfficeRuntime?.storage;
    if (!storage) {
      throw new Error(
        "Tu versión de Office no soporta persistencia de preferencias para Stylistic."
      );
    }
    return storage;
  }
}
