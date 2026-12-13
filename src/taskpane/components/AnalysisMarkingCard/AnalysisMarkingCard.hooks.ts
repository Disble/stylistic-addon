import type { AnalysisMarkingCardClasses } from "./AnalysisMarkingCard.types";
import { useAnalysisMarkingCardStyles } from "./AnalysisMarkingCard.styles";

/** Returns the Griffel classes the marking card wires to its parts. */
export function useAnalysisMarkingCard(): AnalysisMarkingCardClasses {
  return useAnalysisMarkingCardStyles();
}
