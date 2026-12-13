import type {
  SettingsLoadPreferences,
  SettingsSavePreferences,
} from "../SettingsView/SettingsView.types";
import type { ClassSlots } from "../../ClassSlots";

/** Root taskpane application callbacks provided by the composition layer. */
export type AppProps = Readonly<{
  onAnalyze: () => Promise<void> | void;
  onRetryAnalysis: () => Promise<void> | void;
  onCancelAnalysis: () => Promise<void> | void;
  onRetryAnalysisQuery: () => Promise<void> | void;
  onCleanup: () => Promise<void> | void;
  onDisableTrackChanges: () => Promise<void> | void;
  loadPreferences: SettingsLoadPreferences;
  savePreferences: SettingsSavePreferences;
  onHasPendingReviewMemory: () => Promise<boolean>;
  onClearReviewMemory: () => Promise<boolean>;
  onMount?: () => void;
}>;

/** The workflow surfaces, one of which shows at a time. */
export type AppSurfaceName = "restoring" | "idle" | "error" | "progress" | "results";

/** The mutually exclusive full-viewport surfaces the workflow can show. */
export type AppSurfaces = Readonly<{
  isHeroError: boolean;
  isHeroProgress: boolean;
  isIdle: boolean;
  isRestoringReview: boolean;
  /** The one surface the workflow shows; the flags above are what it is picked from. */
  surface: AppSurfaceName;
}>;

/** Griffel class slots consumed by the App component. */
export type AppClasses = ClassSlots<"workflow" | "toolbar">;
