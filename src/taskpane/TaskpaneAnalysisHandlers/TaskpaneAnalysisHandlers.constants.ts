import type { TaskpaneAnalysisHandlersState } from "./TaskpaneAnalysisHandlers.types";

/**
 * Module-level bookkeeping of the analysis handlers: whether a run waits for queued
 * resolutions, and the paragraphs read for the analysis that can still be queried again
 * (its suggestions are addressed against it when the retried query brings them).
 */
export const ANALYSIS_HANDLERS_STATE: TaskpaneAnalysisHandlersState = {
  isWaitingForQueuedResolutions: false,
  retryableSnapshot: undefined,
};
