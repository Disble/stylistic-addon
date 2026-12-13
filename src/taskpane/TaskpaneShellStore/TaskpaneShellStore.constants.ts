import { create } from "zustand";
import { isApplyFailureReportingEnabled } from "../../domain/diagnostics/PreferenceGatedApplyFailureDiagnostics";
import { beginAnalysisWaiting } from "../AnalysisWaitingState";
import { INITIAL_TASKPANE_ASYNC_ANALYSIS_SESSION_STATE } from "../TaskpaneAsyncAnalysisSession";
import type { TaskpaneShellState, TaskpaneShellTimers } from "./TaskpaneShellStore.types";

/** Milliseconds a status message remains visible before auto-hide. */
export const STATUS_DISPLAY_MS = 4000;

/** Milliseconds the progress area waits before hiding after completion. */
export const HIDE_PROGRESS_DELAY_MS = 1000;

/** Initial shell presentation state for taskpane boot and test resets. */
export const INITIAL_TASKPANE_SHELL_STATE: TaskpaneShellState = {
  analysisError: {
    message: "",
    retryKind: "full-retry",
    visible: false,
  },
  cleanupVisible: false,
  disableTrackChangesCtaVisible: false,
  isCleanupLoading: false,
  isDisableTrackChangesLoading: false,
  isAnalyzeLoading: false,
  // The pane opens while the saved review is unread; the bootstrap clears this.
  isRestoringReview: true,
  isReviewClosed: false,
  selectedGenero: "narrativa-literaria",
  reportApplyFailures: isApplyFailureReportingEnabled(undefined),
  // On until the user turns it off: today's documents keep their comments.
  insertWordComments: true,
  progress: {
    message: "",
    visible: false,
    asyncSession: INITIAL_TASKPANE_ASYNC_ANALYSIS_SESSION_STATE,
  },
  status: {
    message: "",
    type: "success",
    visible: false,
  },
  waiting: beginAnalysisWaiting(0),
};

/** Zustand store holding the reactive taskpane shell state. */
export const useTaskpaneShellStore = create<TaskpaneShellState>()(
  () => INITIAL_TASKPANE_SHELL_STATE
);

/** Pending auto-hide timers of the progress area and the status message. */
export const TASKPANE_SHELL_TIMERS: TaskpaneShellTimers = {
  hideProgress: undefined,
  hideStatus: undefined,
};
