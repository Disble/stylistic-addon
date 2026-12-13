import type { AnalysisProgressView } from "../../analysis/Analysis.types";
import type { ApplySuggestionsResult } from "../../DocumentApplication.types";
import type { Suggestion } from "../../suggestion/Suggestion.types";
import type { PipelineState } from "../PipelineStateMachine";

/** Pipeline phase reported by document-application progress callbacks. */
export type AnalysisPhase = "applying";

/** Progress callback emitted by adapter-level suggestion application. */
export type ProgressCallback = (
  phase: AnalysisPhase,
  current: number,
  total: number,
  message: string
) => void;

/** A suggestion the document is about to write, and where it falls in the batch. */
export interface SuggestionMarkingEvent {
  /** The suggestion about to be written in the document. */
  suggestion: Suggestion;

  /** 1-based order in which suggestions start being marked. */
  position: number;

  /** Number of suggestions in the batch being marked. */
  total: number;
}

/** Callback the document invokes before it writes each suggestion. */
export type SuggestionMarkingCallback = (event: SuggestionMarkingEvent) => void;

/**
 * Observer for pipeline lifecycle events.
 * All methods are optional — implement only what you need.
 */
export interface PipelineObserver {
  /** Called when a pipeline phase begins. */
  onPhaseStart?(phase: PipelineState, message: string): void;

  /** Called periodically during a phase to report incremental progress. */
  onProgress?(current: number, total: number, message: string): void;

  /** Called when the pass, section or profile status of the analysis changes while it is polled. */
  onAnalysisProgress?(view: AnalysisProgressView): void;

  /** Called once Word has named the document being analysed; never called when it gives no title. */
  onDocumentTitle?(title: string): void;

  /** Called before the document writes each suggestion, while the applying phase runs. */
  onSuggestionMarking?(event: SuggestionMarkingEvent): void;

  /** Called when a pipeline phase completes successfully. */
  onPhaseComplete?(phase: PipelineState): void;

  /** Called when the pipeline encounters a recoverable or fatal error. */
  onError?(phase: PipelineState, error: Error | string): void;

  /** Called when the pipeline completes (success or partial success). */
  onComplete?(
    suggestions: Suggestion[],
    result: ApplySuggestionsResult,
    chunkErrors: string[],
    isSelection: boolean
  ): void;

  /** Called when the pipeline is aborted before reaching `done`. */
  onAbort?(reason: string): void;
}
