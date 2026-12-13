import type { AnalysisJourneyClasses } from "./AnalysisJourney.types";
import { useAnalysisJourneyStyles } from "./AnalysisJourney.styles";

/** Returns the Griffel classes the journey wires to its parts. */
export function useAnalysisJourney(): AnalysisJourneyClasses {
  return useAnalysisJourneyStyles();
}
