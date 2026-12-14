import { isAnalysisPass } from "../../domain/analysis/Analysis.helpers";
import type { AnalysisProgressView } from "../../domain/analysis/Analysis.types";
import type { SuggestionMarkingEvent } from "../../domain/pipeline/PipelineEvents";
import type { AnalysisWaitingState } from "./AnalysisWaitingState.types";

/** Returns the state of a wait that just began: analysing, with nothing reported yet. */
export function beginAnalysisWaiting(): AnalysisWaitingState {
  return {
    stage: "analyzing",
    analysis: null,
    sawInstructions: false,
    sectionStartedAtMs: {},
    marking: null,
    documentTitle: null,
  };
}

/**
 * Records what the hub reported while the analysis is polled. Each section of a
 * pass is stamped the first time it is seen, and the stamps restart with the
 * pass. A view without progress keeps the stamps, so the illustrative layer
 * does not rewind while the hub has no running part. A pass this add-in does
 * not know keeps the last known progress, so the journey does not jump.
 */
export function recordAnalysisView(
  state: AnalysisWaitingState,
  view: AnalysisProgressView,
  nowMs: number
): AnalysisWaitingState {
  const progress = view.progress;
  if (progress === null) {
    return { ...state, analysis: view };
  }
  if (!isAnalysisPass(progress.pass)) {
    return { ...state, analysis: { ...view, progress: state.analysis?.progress ?? null } };
  }

  const samePass = state.analysis?.progress?.pass === progress.pass;
  const stamps = samePass ? state.sectionStartedAtMs : {};
  return {
    ...state,
    analysis: view,
    sawInstructions: state.sawInstructions || progress.pass === "instructions",
    sectionStartedAtMs:
      stamps[progress.section] === undefined ? { ...stamps, [progress.section]: nowMs } : stamps,
  };
}

/** Records the name Word gave the document being analysed. */
export function recordDocumentTitle(
  state: AnalysisWaitingState,
  title: string
): AnalysisWaitingState {
  return { ...state, documentTitle: title };
}

/** Moves the wait to Word locating the suggestions, once the document starts applying them. */
export function enterAnalysisLocating(state: AnalysisWaitingState): AnalysisWaitingState {
  return { ...state, stage: "locating" };
}

/** Records the suggestion Word is about to mark; the one before it now counts as marked. */
export function recordSuggestionMarking(
  state: AnalysisWaitingState,
  event: SuggestionMarkingEvent
): AnalysisWaitingState {
  const previous = state.marking;
  return {
    ...state,
    stage: "marking",
    marking: {
      current: event,
      markedCategories: previous
        ? [...previous.markedCategories, previous.current.suggestion.category]
        : [],
    },
  };
}
