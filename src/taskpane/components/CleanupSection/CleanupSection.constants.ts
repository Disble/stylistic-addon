import type { ActionButtonSectionProps } from "../ActionButtonSection";

/** Fixed copy, test ids and appearance the shared action section renders for this call to action. */
export const CLEANUP_ACTION: Pick<
  ActionButtonSectionProps,
  "appearance" | "label" | "loadingLabel" | "buttonTestId" | "spinnerTestId"
> = {
  appearance: "secondary",
  label: "Limpiar comentarios resueltos",
  loadingLabel: "Limpiando...",
  buttonTestId: "cleanup-button",
  spinnerTestId: "cleanup-spinner",
};
