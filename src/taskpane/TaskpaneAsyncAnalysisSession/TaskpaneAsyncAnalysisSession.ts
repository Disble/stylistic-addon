import {
  INITIAL_TASKPANE_ASYNC_ANALYSIS_SESSION_STATE,
  useTaskpaneAsyncAnalysisSessionStore,
} from "./TaskpaneAsyncAnalysisSession.constants";
import { resolveAsyncAnalysisPhase } from "./TaskpaneAsyncAnalysisSession.helpers";
import type {
  TaskpaneAsyncAnalysisSessionSnapshot,
  TaskpaneAsyncAnalysisSessionState,
} from "./TaskpaneAsyncAnalysisSession.types";

/** Returns the current async analysis session snapshot. */
export function getTaskpaneAsyncAnalysisSessionState(): TaskpaneAsyncAnalysisSessionState {
  return useTaskpaneAsyncAnalysisSessionStore.getState();
}

/** Marks the beginning of a new start/poll cycle for the active session. */
export function startTaskpaneAsyncAnalysisSession(): void {
  useTaskpaneAsyncAnalysisSessionStore.setState({
    phase: "submitting",
    isSelection: false,
    activeAnalysisId: null,
    retryableAnalysisId: null,
  });
}

/** Publishes the current analysis snapshot into the taskpane session store. */
export function setTaskpaneAsyncAnalysisSnapshot(
  snapshot: TaskpaneAsyncAnalysisSessionSnapshot
): void {
  useTaskpaneAsyncAnalysisSessionStore.setState({
    phase: resolveAsyncAnalysisPhase(snapshot),
    isSelection: snapshot.isSelection,
    activeAnalysisId: snapshot.activeAnalysisId,
    retryableAnalysisId: snapshot.retryableAnalysisId,
  });
}

/** Marks that the frontend is sending the backend cancellation request. */
export function setTaskpaneAsyncAnalysisCanceling(): void {
  useTaskpaneAsyncAnalysisSessionStore.setState((state) => ({
    ...state,
    phase: "canceling",
  }));
}

/** Clears the async analysis session after success, terminal failure, or explicit cancel. */
export function clearTaskpaneAsyncAnalysisSession(): void {
  useTaskpaneAsyncAnalysisSessionStore.setState(
    INITIAL_TASKPANE_ASYNC_ANALYSIS_SESSION_STATE,
    true
  );
}
