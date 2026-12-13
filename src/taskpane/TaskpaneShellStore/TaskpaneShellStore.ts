import type { AnalysisProgressView } from "../../domain/analysis/Analysis.types";
import type { SuggestionMarkingEvent } from "../../domain/pipeline/PipelineEvents";
import type { PipelineState } from "../../domain/pipeline/PipelineStateMachine";
import {
  beginAnalysisWaiting,
  enterAnalysisLocating,
  recordAnalysisView,
  recordDocumentTitle,
  recordSuggestionMarking,
} from "../AnalysisWaitingState";
import { getTaskpaneAsyncAnalysisSessionState } from "../TaskpaneAsyncAnalysisSession";
import type { AnalysisProfileId } from "../../domain/Profile.types";
import {
  HIDE_PROGRESS_DELAY_MS,
  INITIAL_TASKPANE_SHELL_STATE,
  STATUS_DISPLAY_MS,
  TASKPANE_SHELL_TIMERS,
  useTaskpaneShellStore,
} from "./TaskpaneShellStore.constants";
import { patchTaskpaneProgress } from "./TaskpaneShellStore.helpers";
import type {
  TaskpaneAnalysisRetryKind,
  TaskpaneShellState,
  TaskpaneStatusType,
} from "./TaskpaneShellStore.types";

/** Returns the current immutable shell state snapshot. */
export function getTaskpaneShellState(): TaskpaneShellState {
  return useTaskpaneShellStore.getState();
}

/** Sets the loading state for the analyze CTA and related shell controls. */
export function setTaskpaneAnalyzeLoading(isAnalyzeLoading: boolean): void {
  useTaskpaneShellStore.setState({ isAnalyzeLoading });
}

/** Sets the selected analysis profile used by the composition root. */
export function setTaskpaneSelectedGenero(selectedGenero: AnalysisProfileId): void {
  useTaskpaneShellStore.setState({ selectedGenero });
}

/** Sets whether apply failures are reported to the hub. */
export function setTaskpaneReportApplyFailures(reportApplyFailures: boolean): void {
  useTaskpaneShellStore.setState({ reportApplyFailures });
}

/** Sets whether applied suggestions add Word comments. */
export function setTaskpaneInsertWordComments(insertWordComments: boolean): void {
  useTaskpaneShellStore.setState({ insertWordComments });
}

/** Sets whether the review saved in the document is still being read. */
export function setTaskpaneRestoringReview(isRestoringReview: boolean): void {
  useTaskpaneShellStore.setState({ isRestoringReview });
}

/** Sets whether the home screen reports that the review was closed. */
export function setTaskpaneReviewClosed(isReviewClosed: boolean): void {
  useTaskpaneShellStore.setState({ isReviewClosed });
}

/** Sets the cleanup CTA visibility. */
export function setTaskpaneCleanupVisible(cleanupVisible: boolean): void {
  useTaskpaneShellStore.setState({ cleanupVisible });
}

/** Sets the loading state of the cleanup CTA. */
export function setTaskpaneCleanupLoading(isCleanupLoading: boolean): void {
  useTaskpaneShellStore.setState({ isCleanupLoading });
}

/** Sets the Track Changes CTA visibility. */
export function setTaskpaneDisableTrackChangesCtaVisible(
  disableTrackChangesCtaVisible: boolean
): void {
  useTaskpaneShellStore.setState({ disableTrackChangesCtaVisible });
}

/** Sets the loading state of the Track Changes CTA. */
export function setTaskpaneDisableTrackChangesLoading(isDisableTrackChangesLoading: boolean): void {
  useTaskpaneShellStore.setState({ isDisableTrackChangesLoading });
}

/** Clears any visible analysis error surface from the active taskpane session. */
export function clearTaskpaneAnalysisError(): void {
  useTaskpaneShellStore.setState((state) => ({
    analysisError: {
      ...state.analysisError,
      visible: false,
    },
  }));
}

/** Publishes an explicit analysis error surface that survives until the next action. */
export function showTaskpaneAnalysisError(
  message: string,
  retryKind: TaskpaneAnalysisRetryKind
): void {
  useTaskpaneShellStore.setState({
    analysisError: {
      message,
      retryKind,
      visible: true,
    },
  });
}

/** Updates the visible progress state. */
export function updateTaskpaneProgress(message: string): void {
  clearTimeout(TASKPANE_SHELL_TIMERS.hideProgress);
  useTaskpaneShellStore.setState({
    progress: {
      message,
      visible: true,
      asyncSession: getTaskpaneAsyncAnalysisSessionState(),
    },
  });
}

/** Hides the progress area after the existing UX delay. */
export function hideTaskpaneProgress(): void {
  clearTimeout(TASKPANE_SHELL_TIMERS.hideProgress);
  TASKPANE_SHELL_TIMERS.hideProgress = setTimeout(() => {
    patchTaskpaneProgress({ visible: false });
  }, HIDE_PROGRESS_DELAY_MS);
}

/** Hides the progress area immediately when the UX must switch surfaces right away. */
export function clearTaskpaneProgress(): void {
  clearTimeout(TASKPANE_SHELL_TIMERS.hideProgress);
  TASKPANE_SHELL_TIMERS.hideProgress = undefined;
  patchTaskpaneProgress({ visible: false });
}

/** Rehydrates the progress sub-state with the latest async session snapshot. */
export function syncTaskpaneAsyncAnalysisProgressSession(): void {
  patchTaskpaneProgress({});
}

/** Starts a fresh wait on the waiting screen, stamped with the current time. */
export function beginTaskpaneAnalysisWaiting(): void {
  useTaskpaneShellStore.setState({ waiting: beginAnalysisWaiting(Date.now()) });
}

/** Moves the waiting screen along when the pipeline enters a phase that has its own step. */
export function recordTaskpaneWaitingPhase(phase: PipelineState): void {
  if (phase === "applying") {
    useTaskpaneShellStore.setState((state) => ({ waiting: enterAnalysisLocating(state.waiting) }));
  }
}

/** Records what the hub reported about the analysis in progress. */
export function recordTaskpaneAnalysisView(view: AnalysisProgressView): void {
  useTaskpaneShellStore.setState((state) => ({
    waiting: recordAnalysisView(state.waiting, view, Date.now()),
  }));
}

/** Records the name Word gave the document being analysed. */
export function recordTaskpaneDocumentTitle(title: string): void {
  useTaskpaneShellStore.setState((state) => ({
    waiting: recordDocumentTitle(state.waiting, title),
  }));
}

/** Records the suggestion Word is about to mark. */
export function recordTaskpaneSuggestionMarking(event: SuggestionMarkingEvent): void {
  useTaskpaneShellStore.setState((state) => ({
    waiting: recordSuggestionMarking(state.waiting, event),
  }));
}

/** Shows a transient status-bar message and auto-hides it. */
export function showTaskpaneStatus(message: string, type: TaskpaneStatusType): void {
  clearTimeout(TASKPANE_SHELL_TIMERS.hideStatus);
  useTaskpaneShellStore.setState({
    status: {
      message,
      type,
      visible: true,
    },
  });

  TASKPANE_SHELL_TIMERS.hideStatus = setTimeout(() => {
    useTaskpaneShellStore.setState((state) => ({
      status: {
        ...state.status,
        visible: false,
      },
    }));
  }, STATUS_DISPLAY_MS);
}

/** Resets shell state and timers for deterministic tests. */
export function resetTaskpaneShellState(): void {
  clearTimeout(TASKPANE_SHELL_TIMERS.hideProgress);
  clearTimeout(TASKPANE_SHELL_TIMERS.hideStatus);
  TASKPANE_SHELL_TIMERS.hideProgress = undefined;
  TASKPANE_SHELL_TIMERS.hideStatus = undefined;
  useTaskpaneShellStore.setState(INITIAL_TASKPANE_SHELL_STATE, true);
}
