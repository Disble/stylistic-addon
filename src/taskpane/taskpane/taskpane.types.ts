import type { PipelineStateMachine } from "../../domain/pipeline/PipelineStateMachine";
import type { ReviewLedgerRepository } from "../../domain/review/ReviewLedgerRepository";
import type { TaskpaneAnalysisHandlersRuntime } from "../TaskpaneAnalysisHandlers";
import type { TaskpaneBootstrapRuntime } from "../TaskpaneBootstrap";

/** Everything the taskpane handlers share, built once by the composition root. */
export interface TaskpaneComposition {
  /** Runtime injected into the extracted analysis handlers. */
  analysisHandlersRuntime: TaskpaneAnalysisHandlersRuntime;
  /** Runtime injected into the bootstrap and settings handlers. */
  bootstrapRuntime: TaskpaneBootstrapRuntime;
  /** Hub API token read from the page, or undefined when not served by the hub. */
  hubToken: string | undefined;
  /** Repository that persists the review ledger in the document. */
  reviewLedgerRepository: ReviewLedgerRepository;
  /** State machine that prevents concurrent analysis runs. */
  stateMachine: PipelineStateMachine;
}
