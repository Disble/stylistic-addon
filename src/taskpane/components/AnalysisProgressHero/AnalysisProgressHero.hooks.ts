import type { AnalysisProgressHeroClasses } from "./AnalysisProgressHero.types";
import { useAnalysisProgressHeroStyles } from "./AnalysisProgressHero.styles";

/** Returns Griffel classes consumed by the hero-style analysis-progress surface. */
export function useAnalysisProgressHero(): AnalysisProgressHeroClasses {
  return useAnalysisProgressHeroStyles();
}
