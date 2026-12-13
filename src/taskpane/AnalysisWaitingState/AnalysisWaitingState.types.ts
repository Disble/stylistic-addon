import type { AnalysisProgressView, AnalysisSection } from "../../domain/analysis/Analysis.types";
import type { SuggestionMarkingEvent } from "../../domain/pipeline/PipelineEvents";

/** Where the waiting screen is: the hub analysing, Word locating suggestions, or Word marking them. */
type AnalysisWaitingStage = "analyzing" | "locating" | "marking";

/** The suggestion Word is marking now, and the categories of those already marked. */
type AnalysisMarkingProgress = Readonly<{
  /** The suggestion being written in the document. */
  current: SuggestionMarkingEvent;
  /** Category of every suggestion that was marked before the current one, in marking order. */
  markedCategories: readonly string[];
}>;

/** Everything the waiting screen shows, gathered from the pipeline events of one analysis. */
export type AnalysisWaitingState = Readonly<{
  stage: AnalysisWaitingStage;
  /** Wall-clock time the wait began, in milliseconds. */
  startedAtMs: number;
  /** Last view the hub reported; `null` until its first poll answers. */
  analysis: AnalysisProgressView | null;
  /** Whether the hub reported an instructions pass; a hub that skips it never does. */
  sawInstructions: boolean;
  /** When each section of the current pass was first seen, in wall-clock milliseconds. */
  sectionStartedAtMs: Readonly<Partial<Record<AnalysisSection, number>>>;
  /** Marking progress, once Word starts writing suggestions. */
  marking: AnalysisMarkingProgress | null;
  /** Name of the document being analysed; `null` when Word gave none. */
  documentTitle: string | null;
}>;
