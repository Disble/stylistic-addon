import type { SectionPillView } from "../../AnalysisWaitingView";
import type { ClassSlots } from "../../ClassSlots";

/** Props of the Leyendo / Anotando / Repasando pills. */
export type AnalysisSectionPillsProps = Readonly<{
  sections: readonly SectionPillView[];
}>;

/** Griffel class slots of the section pills. */
export type AnalysisSectionPillsClasses = ClassSlots<
  "root" | "pill" | "pillActive" | "pillDone" | "dot" | "dotDone" | "dotActive" | "srOnly"
>;
