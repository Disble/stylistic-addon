import type { ActionButtonSectionProps } from "../ActionButtonSection";

/** Fixed copy, test ids and appearance the shared action section renders for this call to action. */
export const DISABLE_TRACK_CHANGES_ACTION: Pick<
  ActionButtonSectionProps,
  "appearance" | "label" | "loadingLabel" | "buttonTestId" | "spinnerTestId"
> = {
  appearance: "secondary",
  label: "Desactivar control de cambios",
  loadingLabel: "Desactivando...",
  buttonTestId: "disable-track-changes-button",
  spinnerTestId: "disable-track-changes-spinner",
};
