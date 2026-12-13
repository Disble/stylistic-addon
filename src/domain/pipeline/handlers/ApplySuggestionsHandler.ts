/* global console */

/**
 * ApplySuggestionsHandler — last phase of the analysis pipeline.
 *
 * Addresses the suggestions of the analysis against the snapshot read in
 * phase 1 and applies the addressed ones as native Word review artifacts
 * (`applyAnalysisSuggestions`).
 *
 * The phase start is emitted first. Progress is reported per suggestion via
 * `ProgressCallback`, which maps to `PipelineEventEmitter.emitProgress()`, and
 * each suggestion the document is about to write is announced through
 * `PipelineEventEmitter.emitSuggestionMarking()` for the UI.
 *
 * After completion, emits the final `onComplete` event with every suggestion
 * of the analysis and the result, and reports the failures through the
 * diagnostics port without waiting for it.
 *
 * @module ApplySuggestionsHandler
 */

import { applyAnalysisSuggestions } from "../../addressing/applyAnalysisSuggestions";
import { reportApplyFailures } from "../../diagnostics/reportApplyFailures";
import type { IApplyFailureDiagnosticsPort } from "../../ports";
import type { PipelineContext } from "../PipelineContext";
import type { AnalysisPhase, ProgressCallback, SuggestionMarkingCallback } from "../PipelineEvents";
import type { PipelineHandler } from "./ReadTextHandler";

/** Addresses and applies the suggestions of the analysis. */
export class ApplySuggestionsHandler implements PipelineHandler {
  constructor(private readonly applyFailureDiagnostics: IApplyFailureDiagnosticsPort) {}

  async handle(ctx: PipelineContext, next: () => Promise<void>): Promise<void> {
    if (!ctx.rawSuggestions || !ctx.snapshot) {
      throw new Error("ApplySuggestionsHandler requires ctx.rawSuggestions and ctx.snapshot.");
    }
    const suggestions = ctx.rawSuggestions;
    console.log(
      `📝 [ApplySuggestionsHandler] Aplicando ${suggestions.length} sugerencias como Track Changes...`
    );

    // Bridge: ProgressCallback → PipelineEventEmitter
    const onProgress: ProgressCallback = (
      _phase: AnalysisPhase,
      current: number,
      total: number,
      message: string
    ) => {
      ctx.emitter.emitProgress(current, total, message);
    };

    // Bridge: SuggestionMarkingCallback → PipelineEventEmitter
    const onMarking: SuggestionMarkingCallback = (event) => {
      ctx.emitter.emitSuggestionMarking(event);
    };

    ctx.emitter.emitPhaseStart("applying", "Marcando sugerencias en el documento...");
    const result = await applyAnalysisSuggestions(
      ctx.documentPort,
      ctx.snapshot,
      suggestions,
      onProgress,
      onMarking
    );
    console.log(
      `📝 [ApplySuggestionsHandler] Resultado: ${result.successCount} aplicadas, ${result.failedSuggestions.length} fallidas`
    );

    ctx.result = result;
    reportApplyFailures(this.applyFailureDiagnostics, ctx.documentUuid, result.failedSuggestions);
    ctx.emitter.emitPhaseComplete("applying");
    ctx.emitter.emitComplete(suggestions, result, ctx.chunkErrors ?? [], ctx.isSelection ?? false);

    await next();
  }
}
