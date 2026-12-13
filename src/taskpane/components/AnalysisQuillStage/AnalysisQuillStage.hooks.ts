import type { AnalysisQuillStageClasses } from "./AnalysisQuillStage.types";
import { useAnalysisQuillStageStyles } from "./AnalysisQuillStage.styles";

/** Returns the Griffel classes the quill stage wires to its parts. */
export function useAnalysisQuillStage(): AnalysisQuillStageClasses {
  return useAnalysisQuillStageStyles();
}
