import type { SwitchSectionContent } from "../SwitchSection";

/** Visible label of the apply-failure reporting switch. */
export const APPLY_FAILURE_REPORTING_LABEL =
  "Enviar al hub las sugerencias que no se pudieron aplicar";

/**
 * Explains what the switch sends, what the hub keeps and where it can go, so
 * the user can decide: the setting is on by default and each report carries
 * excerpts of the document.
 */
export const APPLY_FAILURE_REPORTING_DESCRIPTION =
  "Cuando Word no puede aplicar una sugerencia, Stylistic envía al hub de este equipo " +
  "la sugerencia y fragmentos de tu documento cercanos a donde falló, y el hub los " +
  "guarda en su registro para poder corregir el fallo. El registro se queda en este " +
  "equipo y solo sale de él si lo exportas desde el hub.";

/** Copy and test id the shared switch section renders for the apply-failure reporting setting. */
export const APPLY_FAILURE_REPORTING_SWITCH: SwitchSectionContent = {
  label: APPLY_FAILURE_REPORTING_LABEL,
  hint: APPLY_FAILURE_REPORTING_DESCRIPTION,
  testId: "apply-failure-reporting-switch",
};
