import type { AnalysisCategoryPillsClasses } from "./AnalysisCategoryPills.types";
import { useAnalysisCategoryPillsStyles } from "./AnalysisCategoryPills.styles";

/** Returns the Griffel classes the category pills wire to their parts. */
export function useAnalysisCategoryPills(): AnalysisCategoryPillsClasses {
  return useAnalysisCategoryPillsStyles();
}
