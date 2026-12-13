import type { CategoryPillView } from "../../AnalysisWaitingView";
import type { ClassSlots } from "../../ClassSlots";

/** Props of the editorial category pills. */
export type AnalysisCategoryPillsProps = Readonly<{
  categories: readonly CategoryPillView[];
}>;

/** Griffel class slots of the category pills. */
export type AnalysisCategoryPillsClasses = ClassSlots<
  "root" | "pill" | "pillFocus" | "pillLit" | "pillSeen"
>;
