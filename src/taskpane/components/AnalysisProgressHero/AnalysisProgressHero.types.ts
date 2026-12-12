import type { useAnalysisProgressHeroStyles } from "./AnalysisProgressHero.styles";
import type { TaskpaneShellProgress } from "../../TaskpaneShellStore";

/** Props required to render the hero-style analysis-in-progress surface. */
export type AnalysisProgressHeroProps = Readonly<{
  progress: TaskpaneShellProgress;
  onCancelAnalysis: () => Promise<void> | void;
  onRetryAnalysisQuery: () => Promise<void> | void;
}>;

/** Griffel class slots consumed by the analysis-progress hero. */
export type AnalysisProgressHeroClasses = Readonly<
  Pick<
    ReturnType<typeof useAnalysisProgressHeroStyles>,
    | "illustration"
    | "illustrationDoc"
    | "illustrationWand"
    | "illustrationSparkle"
    | "illustrationSparkle1"
    | "illustrationSparkle2"
    | "illustrationSparkle3"
    | "illustrationLine"
    | "illustrationLineDelay1"
    | "illustrationLineDelay2"
    | "illustrationLineDelay3"
    | "illustrationLineDelay4"
    | "illustrationLineDelay5"
    | "illustrationLineDelay6"
    | "progressField"
    | "primaryButton"
  >
>;
