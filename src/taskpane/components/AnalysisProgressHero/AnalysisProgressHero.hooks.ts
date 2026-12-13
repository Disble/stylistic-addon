import * as React from "react";
import { deriveWaitingView } from "../../AnalysisWaitingView";
import { CLOCK_INTERVAL_MS } from "./AnalysisProgressHero.constants";
import { toInstructionsExcerpt } from "./AnalysisProgressHero.helpers";
import { useAnalysisProgressHeroStyles } from "./AnalysisProgressHero.styles";
import type {
  AnalysisProgressHeroModel,
  AnalysisProgressHeroModelInput,
} from "./AnalysisProgressHero.types";

/**
 * Gathers what the waiting screen draws: the view derived from the pipeline
 * events and a local clock, the excerpt of the saved instructions (read once
 * the instructions pass shows), and the two-step cancel confirmation.
 */
export function useAnalysisProgressHero(
  input: AnalysisProgressHeroModelInput
): AnalysisProgressHeroModel {
  const { waiting, pipelineMessage, canCancel, loadPreferences, onCancelAnalysis } = input;
  const classes = useAnalysisProgressHeroStyles();

  const [now, setNow] = React.useState(() => Date.now());
  React.useEffect(() => {
    const timer = setInterval(() => setNow(Date.now()), CLOCK_INTERVAL_MS);
    return () => clearInterval(timer);
  }, []);
  const view = deriveWaitingView(waiting, now, pipelineMessage);

  // A failure or an empty text leaves the excerpt hidden.
  const [instructions, setInstructions] = React.useState<string | null>(null);
  const wantsInstructions = view.showInstructions;
  React.useEffect(() => {
    if (!wantsInstructions) {
      return undefined;
    }
    let isCurrent = true;
    loadPreferences().then(
      (preferences) => {
        if (isCurrent) {
          setInstructions(toInstructionsExcerpt(preferences.correctionInstructions));
        }
      },
      () => undefined
    );
    return () => {
      isCurrent = false;
    };
  }, [wantsInstructions, loadPreferences]);

  const [isAsking, setIsAsking] = React.useState(false);
  const ask = React.useCallback(() => setIsAsking(true), []);
  const keepWaiting = React.useCallback(() => setIsAsking(false), []);
  const confirm = React.useCallback(() => {
    setIsAsking(false);
    void onCancelAnalysis();
  }, [onCancelAnalysis]);

  return {
    classes,
    view,
    instructions,
    cancel: { isConfirming: isAsking && canCancel, ask, keepWaiting, confirm },
  };
}
