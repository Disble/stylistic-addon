/** Stable heading id wired into the analysis-progress hero section. */
export const ANALYSIS_PROGRESS_TITLE_ID = "analysis-progress-hero-title";

/** Title of the waiting screen, over the headline of the step under way. */
export const ANALYSIS_PROGRESS_TITLE = "Analizando tu texto";

/** How often the waiting screen's local clock ticks: enough for the illustrative layer, light on Word. */
export const CLOCK_INTERVAL_MS = 400;

/** Longest excerpt of the correction instructions kept for display, in characters. */
export const INSTRUCTIONS_EXCERPT_MAX_LENGTH = 280;

/** Copy of the cancel confirmation. */
export const CANCEL_COPY = {
  ask: "Cancelar",
  keepWaiting: "Seguir esperando",
  confirm: "Sí, cancelar",
  hint: "Se pierde lo que ya llevamos corregido.",
  retryQuery: "Reintentar consulta",
  elapsed: "Tiempo transcurrido: ",
} as const;
