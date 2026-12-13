import type { StageView } from "../../AnalysisWaitingView";
import type { ClassSlots } from "../../ClassSlots";

/** Props of the stage: the quill, the page it writes on and the notices around it. */
export type AnalysisQuillStageProps = Readonly<{
  stage: StageView;
  /** What a screen reader hears for the drawing. */
  label: string;
}>;

/** Griffel class slots of the quill stage. */
export type AnalysisQuillStageClasses = ClassSlots<
  | "root"
  | "svg"
  | "quill"
  | "quillRead"
  | "quillWrite"
  | "bob"
  | "twinkle"
  | "ink0"
  | "ink1"
  | "ink2"
  | "ink3"
  | "mark"
  | "band"
  | "sweep"
  | "toastAnchor"
  | "toast"
  | "toastDot"
  | "profileNote"
  | "profileDot"
>;
