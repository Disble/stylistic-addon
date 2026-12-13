import type { AnalysisInstructionsExcerptClasses } from "./AnalysisInstructionsExcerpt.types";
import { useAnalysisInstructionsExcerptStyles } from "./AnalysisInstructionsExcerpt.styles";

/** Returns the Griffel classes the instructions excerpt wires to its parts. */
export function useAnalysisInstructionsExcerpt(): AnalysisInstructionsExcerptClasses {
  return useAnalysisInstructionsExcerptStyles();
}
