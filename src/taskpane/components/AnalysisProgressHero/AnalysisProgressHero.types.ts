import type { AnalysisWaitingState } from "../../AnalysisWaitingState";
import type { WaitingView } from "../../AnalysisWaitingView";
import type { ClassSlots } from "../../ClassSlots";
import type { TaskpaneShellProgress } from "../../TaskpaneShellStore";
import type { SettingsLoadPreferences } from "../SettingsView/SettingsView.types";

/** Props required to render the hero-style analysis-in-progress surface. */
export type AnalysisProgressHeroProps = Readonly<{
  progress: TaskpaneShellProgress;
  /** What the pipeline events told the waiting screen so far. */
  waiting: AnalysisWaitingState;
  /** Reads the user's saved correction instructions, to quote them during their pass. */
  loadPreferences: SettingsLoadPreferences;
  onCancelAnalysis: () => Promise<void> | void;
  onRetryAnalysisQuery: () => Promise<void> | void;
}>;

/** Griffel class slots consumed by the analysis-progress hero. */
type AnalysisProgressHeroClasses = ClassSlots<
  | "root"
  | "header"
  | "titleBlock"
  | "title"
  | "documentName"
  | "elapsed"
  | "srOnly"
  | "now"
  | "headline"
  | "detail"
  | "spacer"
  | "actions"
  | "primaryButton"
  | "hint"
>;

/** What the hero hook needs to derive its model. */
export type AnalysisProgressHeroModelInput = Readonly<{
  waiting: AnalysisWaitingState;
  /** Whether the analysis can be cancelled right now. */
  canCancel: boolean;
  loadPreferences: SettingsLoadPreferences;
  onCancelAnalysis: () => Promise<void> | void;
}>;

/** The steps of the cancel confirmation. */
type AnalysisCancelConfirmation = Readonly<{
  /** Whether the user asked to cancel and has not answered yet. */
  isConfirming: boolean;
  ask: () => void;
  keepWaiting: () => void;
  confirm: () => void;
}>;

/** Everything the hero draws, ready for the presentational component. */
export type AnalysisProgressHeroModel = Readonly<{
  classes: AnalysisProgressHeroClasses;
  view: WaitingView;
  /** Excerpt of the user's saved correction instructions; `null` when there is none to show. */
  instructions: string | null;
  cancel: AnalysisCancelConfirmation;
}>;
