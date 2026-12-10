/**
 * BatchApplyOrchestrator — coordinates the sequential application of multiple
 * suggestions as tracked changes in Word.
 *
 * Comments are deferred: each command returns a `pendingComment` and the batch
 * returns them all in `pendingComments` without inserting them. Word lays
 * comments out in the background and the next host read waits for it, so the
 * caller inserts them after it has shown the results
 * (`IDocumentPort.insertPendingComments`).
 *
 * Each suggestion runs in its own `Word.run` context (per-suggestion isolation)
 * to avoid stale ranges after OOXML insertions. Suggestions are applied in
 * reverse document order (end-first) to prevent Content Control boundary
 * interference. Command failures are aggregated so later suggestions can still
 * run (partial success philosophy).
 *
 * Dependencies are injected via the constructor so the orchestrator has no
 * direct coupling to Office.js or WordAdapter internals.
 *
 * @module BatchApplyOrchestrator
 */

import type {
  ApplySuggestionsResult,
  CommandResult,
  PendingSuggestionComment,
  SuggestionApplicationFailure,
} from "../../domain/DocumentApplication.types";
import type { ProgressCallback } from "../../domain/pipeline/PipelineEvents.types";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";
import { applySuggestionObservability } from "../observability/ConsoleApplySuggestionObservabilityAdapter";
import { ApplySuggestionCommand } from "./ApplySuggestionCommand";
import type { ApplySuggestionCommandResult } from "./ApplySuggestionCommand.types";
import {
  inferApplicationFailureReason,
  rebasePendingContexts,
  sortByContextPosition,
} from "./BatchApplyOrchestrator.helpers";
import type { BatchApplyDependencies } from "./BatchApplyOrchestrator.types";
import { getDefaultTextLocator } from "./WordTextLocatorContext";

/**
 * Orchestrates batch suggestion application.
 *
 * Usage:
 * ```ts
 * const orchestrator = new BatchApplyOrchestrator(dependencies);
 * const result = await orchestrator.run(suggestions, onProgress);
 * ```
 */
export class BatchApplyOrchestrator {
  private readonly textLocator = getDefaultTextLocator();

  constructor(private readonly deps: BatchApplyDependencies) {}

  /**
   * Applies suggestions as tracked changes, returning an aggregate result.
   */
  async run(
    suggestions: Suggestion[],
    onProgress?: ProgressCallback
  ): Promise<ApplySuggestionsResult> {
    console.log(`📝 [BatchApplyOrchestrator] applySuggestions: ${suggestions.length} sugerencias`);

    if (suggestions.length === 0) {
      const pendingAfter = await this.deps.getDocumentReviewState();
      return {
        successCount: 0,
        failedSuggestions: [],
        pendingAfter,
        documentState: this.deps.deriveDocumentState(pendingAfter),
        trackChangesActivatedForBatch: false,
        pendingComments: [],
      };
    }

    const pendingSuggestions = await this.sortByContextPosition(suggestions);
    applySuggestionObservability.logPreparedApplicationOrder(pendingSuggestions);

    const failedSuggestions: SuggestionApplicationFailure[] = [];
    let successCount = 0;
    let trackChangesPrepared = false;
    let trackChangesActivatedForBatch = false;
    const rebasedContexts = new Map<string, string>();
    const appliedIds: string[] = [];
    const pendingComments: PendingSuggestionComment[] = [];

    for (const [index, suggestion] of pendingSuggestions.entries()) {
      const trackChangesState = await this.prepareTrackChangesForSuggestion(
        suggestion,
        trackChangesPrepared
      );
      trackChangesPrepared = trackChangesState.trackChangesPrepared;
      if (trackChangesState.activatedForBatch) {
        trackChangesActivatedForBatch = true;
      }

      const commandResult = await this.executeSuggestionCommand(
        suggestion,
        rebasedContexts.get(suggestion.id)
      );
      successCount = this.registerSuggestionOutcome(
        suggestion,
        commandResult,
        failedSuggestions,
        successCount,
        appliedIds
      );

      this.collectPendingComment(commandResult, pendingComments);

      if (commandResult.success && commandResult.mutationPatch) {
        rebasePendingContexts(
          pendingSuggestions.slice(index + 1),
          suggestion,
          commandResult.mutationPatch,
          rebasedContexts
        );
      }

      this.reportApplyProgress(
        onProgress,
        successCount + failedSuggestions.length,
        suggestions.length
      );
    }

    console.log(
      `📝 [BatchApplyOrchestrator] Completado: ${successCount} éxitos, ${failedSuggestions.length} fallos`
    );

    const pendingAfter = await this.deps.getDocumentReviewState();

    return {
      successCount,
      failedSuggestions,
      pendingAfter,
      documentState: this.deps.deriveDocumentState(pendingAfter),
      trackChangesActivatedForBatch,
      pendingComments,
    };
  }

  // -------------------------------------------------------------------------
  // Internal helpers
  // -------------------------------------------------------------------------

  /**
   * Orders suggestions by where each context sits in the current document text,
   * falling back to reverse array order only when that text cannot be read.
   */
  private async sortByContextPosition(suggestions: Suggestion[]): Promise<Suggestion[]> {
    if (suggestions.length <= 1) return suggestions;
    if (!this.deps.readDocumentText) return [...suggestions].reverse();

    try {
      return sortByContextPosition(suggestions, await this.deps.readDocumentText());
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      console.warn(
        `⚠️ [BatchApplyOrchestrator] Document text unavailable for ordering: ${message}`
      );
      return [...suggestions].reverse();
    }
  }

  /**
   * Activates Track Changes once per batch when the current suggestion requires it.
   */
  private async prepareTrackChangesForSuggestion(
    suggestion: Suggestion,
    trackChangesPrepared: boolean
  ): Promise<{ trackChangesPrepared: boolean; activatedForBatch: boolean }> {
    if (trackChangesPrepared || suggestion.type !== "track-change") {
      return { trackChangesPrepared, activatedForBatch: false };
    }

    const activated = await this.deps.ensureTrackChangesActive();

    return {
      trackChangesPrepared: true,
      activatedForBatch: activated,
    };
  }

  /**
   * Executes one suggestion command and normalizes unexpected thrown errors.
   * `rebasedContext` is the suggestion's context after earlier changes of this
   * batch in its sentence; the command tries it only after the original misses.
   */
  private async executeSuggestionCommand(
    suggestion: Suggestion,
    rebasedContext: string | undefined
  ): Promise<ApplySuggestionCommandResult> {
    const command = new ApplySuggestionCommand(suggestion, this.textLocator, { rebasedContext });

    try {
      return await command.execute();
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      return {
        success: false,
        commandId: suggestion.id,
        error: message,
      };
    }
  }

  /** Keeps the deferred comment of a successful command for the caller to insert. */
  private collectPendingComment(
    commandResult: ApplySuggestionCommandResult,
    pendingComments: PendingSuggestionComment[]
  ): void {
    if (commandResult.success && commandResult.pendingComment) {
      pendingComments.push(commandResult.pendingComment);
    }
  }

  /**
   * Updates counters and logs after one command execution.
   */
  private registerSuggestionOutcome(
    suggestion: Suggestion,
    commandResult: CommandResult,
    failedSuggestions: SuggestionApplicationFailure[],
    successCount: number,
    appliedIds: string[]
  ): number {
    if (commandResult.success) {
      console.log(`✅ [BatchApplyOrchestrator] "${suggestion.id}" aplicada`);
      appliedIds.push(suggestion.id);
      return successCount + 1;
    }

    failedSuggestions.push({
      suggestion,
      reason: inferApplicationFailureReason(commandResult),
      message: commandResult.error ?? "Error desconocido al aplicar sugerencia",
      ...(commandResult.locateFailure ? { locateFailure: commandResult.locateFailure } : {}),
      ...(appliedIds.length > 0 ? { appliedBefore: [...appliedIds] } : {}),
    });
    console.warn(`⚠️ [BatchApplyOrchestrator] "${suggestion.id}" falló: ${commandResult.error}`);
    return successCount;
  }

  /**
   * Reports progress through the optional callback.
   */
  private reportApplyProgress(
    onProgress: ProgressCallback | undefined,
    completedCount: number,
    total: number
  ): void {
    if (!onProgress) {
      return;
    }

    onProgress(
      "applying",
      completedCount,
      total,
      `Aplicando sugerencia ${completedCount} de ${total}...`
    );
  }
}
