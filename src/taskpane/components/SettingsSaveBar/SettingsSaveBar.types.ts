import type { ClassSlots } from "../../ClassSlots";

/** Props consumed by the settings save bar. */
export type SettingsSaveBarProps = Readonly<{
  isDirty: boolean;
  isSaving: boolean;
  saveError?: string;
  onSave: () => void;
}>;

/** Griffel class slots consumed by the settings save bar. */
export type SettingsSaveBarClasses = ClassSlots<"root" | "error" | "actions" | "saveButton">;
