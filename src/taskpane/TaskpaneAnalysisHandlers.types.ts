import type { IAnalysisPort, IDocumentPort, IApplyFailureDiagnosticsPort } from "../domain/ports";
import type { AnalysisProfileId } from "../domain/Profile.types";
import type { ReviewLedgerRepository } from "../domain/review/ReviewLedgerRepository";
import { PipelineOrchestrator } from "../domain/pipeline/PipelineOrchestrator";
import { PipelineStateMachine } from "../domain/pipeline/PipelineStateMachine";
import type { ApplySuggestionsResult } from "../domain/DocumentApplication.types";
import type { Suggestion } from "../domain/suggestion/Suggestion.types";
import type { ResultsPanelDeps } from "./SuggestionCardRenderer.types";

/** Mutable cancellation flag shared across taskpane analysis handlers. */
export type TaskpaneCancelState = {
  value: boolean;
};

/** Collaborators required by the taskpane analysis workflow handlers. */
export type TaskpaneAnalysisHandlersRuntime = {
  analysisPort: IAnalysisPort;
  cardRendererDeps: ResultsPanelDeps;
  cancelState: TaskpaneCancelState;
  documentPort: IDocumentPort;
  getSelectedGenero: () => AnalysisProfileId;
  applyFailureDiagnosticsPort: IApplyFailureDiagnosticsPort;
  orchestrator: PipelineOrchestrator;
  refreshCleanupVisibility: () => Promise<void>;
  reviewLedgerRepository: ReviewLedgerRepository;
  stateMachine: PipelineStateMachine;
};

/** What the taskpane knows about a finished analysis once its suggestions were applied. */
export type PublishedAnalysis = {
  /** Hub analysis id; absent when the pipeline did not report one. */
  analysisId: string | undefined;
  suggestions: Suggestion[];
  applyResult: ApplySuggestionsResult;
  chunkErrors: string[];
  isSelection: boolean;
};
