import type {
  TaskpaneAsyncAnalysisSessionSnapshot,
  TaskpaneAsyncAnalysisSessionState,
} from "./TaskpaneAsyncAnalysisSession.types";

/**
 * Resolves the store phase from the latest analysis snapshot.
 * @param snapshot Latest ids reported by the analysis poller.
 * @returns "polling" while a run is active, "retryable-failure" when one can be retried, else "idle".
 */
export function resolveAsyncAnalysisPhase(
  snapshot: TaskpaneAsyncAnalysisSessionSnapshot
): TaskpaneAsyncAnalysisSessionState["phase"] {
  if (snapshot.activeAnalysisId !== null) {
    return "polling";
  }

  if (snapshot.retryableAnalysisId !== null) {
    return "retryable-failure";
  }

  return "idle";
}
