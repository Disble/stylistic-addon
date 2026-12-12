import type { AnalysisProfileId } from "../../../domain/Profile.types";
import type { UserCorrectionPreferences } from "../../../domain/user-preferences/UserCorrectionPreferences.types";
import type { AnalysisProfileOption } from "../AnalysisProfileSection";
import type { ClassSlots } from "../../ClassSlots";

/** Loads the user's persisted correction preferences from the backend. */
export type SettingsLoadPreferences = () => Promise<UserCorrectionPreferences>;

/** Every value the settings form saves at once. */
export type SettingsDraft = Readonly<{
  correctionInstructions: string | null;
  analysisProfile: AnalysisProfileId;
  reportApplyFailures: boolean;
  insertWordComments: boolean;
}>;

/**
 * Persists the full settings form:
 * - PUT the correction instructions to the backend
 * - persist the analysis profile and the apply-failure reporting choice to
 *   OfficeRuntime
 * - commit both into the shell store on success
 *
 * Throws on any failure; nothing is stored locally when the backend save fails.
 */
export type SettingsSavePreferences = (draft: SettingsDraft) => Promise<UserCorrectionPreferences>;

/** Props required to render the full settings view. */
export type SettingsViewProps = Readonly<{
  onBack: () => void;
  loadPreferences: SettingsLoadPreferences;
  savePreferences: SettingsSavePreferences;
  /** Whether any recorded suggestion still waits for the author. */
  onHasPendingReviewMemory: () => Promise<boolean>;
  /** Removes only the review memory; resolves true when it was removed. */
  onClearReviewMemory: () => Promise<boolean>;
}>;

/** Griffel class slots consumed by the settings view. */
export type SettingsViewClasses = ClassSlots<"root" | "header" | "backButton" | "title" | "body">;

/** Constructor dependencies passed to the settings-view hook. */
export type SettingsViewHookDeps = Readonly<{
  loadPreferences: SettingsLoadPreferences;
  savePreferences: SettingsSavePreferences;
}>;

/** View model consumed by the settings-page component. */
export type SettingsViewState = Readonly<{
  classes: SettingsViewClasses;
  analysisProfileOptions: readonly AnalysisProfileOption[];
  isFormDisabled: boolean;
  profileDraft: AnalysisProfileId;
  onProfileChange: (value: AnalysisProfileId) => void;
  correctionInstructionsDraft: string;
  correctionInstructionsMaxLength: number;
  isLoadingPreferences: boolean;
  onCorrectionInstructionsChange: (value: string) => void;
  reportApplyFailuresDraft: boolean;
  onReportApplyFailuresChange: (checked: boolean) => void;
  insertWordCommentsDraft: boolean;
  onInsertWordCommentsChange: (checked: boolean) => void;
  isDirty: boolean;
  isSaving: boolean;
  saveError?: string;
  onSave: () => void;
}>;
