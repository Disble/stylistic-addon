import type { TaskpaneAsyncAnalysisSessionState } from "../TaskpaneAsyncAnalysisSession";
import type { AnalysisProfileId } from "../../domain/Profile.types";
import type { AnalysisWaitingState } from "../AnalysisWaitingState";

/** Visual intent of the transient taskpane status bar. */
export type TaskpaneStatusType = "success" | "error";

/** Retry path exposed by the explicit analysis-error surface. */
export type TaskpaneAnalysisRetryKind = "full-retry" | "retry-query";

/** Persistent-in-session analysis failure state shown outside the status bar. */
export type TaskpaneAnalysisErrorState = Readonly<{
  message: string;
  retryKind: TaskpaneAnalysisRetryKind;
  visible: boolean;
}>;

/** Visible taskpane status-bar payload. */
export type TaskpaneShellStatus = Readonly<{
  message: string;
  type: TaskpaneStatusType;
  visible: boolean;
}>;

/** Visible taskpane pipeline-progress payload. */
export type TaskpaneShellProgress = Readonly<{
  message: string;
  visible: boolean;
  asyncSession: TaskpaneAsyncAnalysisSessionState;
}>;

/** Visibility and loading flags of the call-to-action buttons. */
type TaskpaneShellCtaState = Readonly<{
  cleanupVisible: boolean;
  disableTrackChangesCtaVisible: boolean;
  isCleanupLoading: boolean;
  isDisableTrackChangesLoading: boolean;
  isAnalyzeLoading: boolean;
}>;

/** What the author chose in settings; the shell mirrors the stored choices. */
type TaskpaneShellPreferences = Readonly<{
  selectedGenero: AnalysisProfileId;
  /** Whether apply failures are reported to the hub; mirrors the stored choice. */
  reportApplyFailures: boolean;
  /** Whether applied suggestions add Word comments; mirrors the stored choice. */
  insertWordComments: boolean;
}>;

/** Where the saved review stands: being read back, or just closed by the author. */
type TaskpaneShellReviewState = Readonly<{
  /** Whether the review saved in the document is still being read after the pane opened. */
  isRestoringReview: boolean;
  /** Whether the author just closed the review; the home screen says so until the next analysis. */
  isReviewClosed: boolean;
}>;

/** Root Zustand state for taskpane shell controls. */
export type TaskpaneShellState = TaskpaneShellCtaState &
  TaskpaneShellPreferences &
  TaskpaneShellReviewState &
  Readonly<{
    analysisError: TaskpaneAnalysisErrorState;
    progress: TaskpaneShellProgress;
    status: TaskpaneShellStatus;
    /** What the waiting screen shows of the analysis in progress. */
    waiting: AnalysisWaitingState;
  }>;

/** Handles of the auto-hide timers that the shell store may have pending. */
export type TaskpaneShellTimers = {
  /** Timer that hides the progress area after completion. */
  hideProgress: ReturnType<typeof setTimeout> | undefined;
  /** Timer that hides the status message after its display time. */
  hideStatus: ReturnType<typeof setTimeout> | undefined;
};
