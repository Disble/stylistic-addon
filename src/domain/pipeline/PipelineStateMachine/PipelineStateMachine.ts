/**
 * Pipeline State Machine — enforces valid state transitions for the analysis
 * pipeline lifecycle.
 *
 * **State pattern** implementation. All valid transitions are declared
 * explicitly. Any attempt to transition to an invalid state throws, making
 * bugs immediately visible rather than silently corrupting pipeline state.
 *
 * States:
 * - `idle`       → Pipeline is not running. Ready to start.
 * - `reading`    → Reading text from document or selection.
 * - `connecting` → Verifying backend connectivity.
 * - `chunking`   → Splitting text at paragraph boundaries.
 * - `analyzing`  → Sending chunks to the Mastra workflow sequentially.
 * - `applying`   → Applying suggestions as tracked changes in Word.
 * - `done`       → Pipeline completed. Results available.
 * - `error`      → Pipeline aborted. Error message available.
 *
 * @module PipelineStateMachine
 */

import type { PipelineState } from "./PipelineStateMachine.types";
import { PIPELINE_STATE_TRANSITIONS } from "./PipelineStateMachine.constants";
import { TransitionStateMachine } from "../../stateMachine/TransitionStateMachine";

/**
 * Manages the lifecycle of a single pipeline run.
 *
 * Usage:
 * ```typescript
 * const sm = new PipelineStateMachine();
 * sm.transition("reading");   // idle → reading
 * sm.transition("connecting"); // reading → connecting
 * // ...
 * sm.transition("done");
 * sm.reset();                 // done → idle (ready for next run)
 * ```
 */
export class PipelineStateMachine extends TransitionStateMachine<PipelineState> {
  constructor() {
    super({
      initial: "idle",
      transitions: PIPELINE_STATE_TRANSITIONS,
      name: "PipelineStateMachine",
      logTag: "StateMachine",
    });
  }

  /** Returns `true` if the pipeline is currently executing (not idle/done/error). */
  get isRunning(): boolean {
    return this.current !== "idle" && this.current !== "done" && this.current !== "error";
  }
}
