import { createTaskpaneComposition } from "./taskpane.helpers";

/** Status shown when the task pane was not served by Stylistic Hub, so it has no API token. */
export const HUB_TOKEN_MISSING_MESSAGE =
  "Este panel no recibió el token de Stylistic Hub. Ábrelo desde el hub para analizar.";

/** Composition root of the taskpane, built once when the module loads and reused across runs. */
export const TASKPANE_COMPOSITION = createTaskpaneComposition();
