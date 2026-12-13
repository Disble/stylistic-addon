import type { AnalysisSectionPillsClasses } from "./AnalysisSectionPills.types";
import { useAnalysisSectionPillsStyles } from "./AnalysisSectionPills.styles";

/** Returns the Griffel classes the section pills wire to their parts. */
export function useAnalysisSectionPills(): AnalysisSectionPillsClasses {
  return useAnalysisSectionPillsStyles();
}
