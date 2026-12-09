/**
 * BatchApplyOrchestrator — coordinates the sequential application of multiple
 * suggestions as tracked changes in Word.
 *
 * Comments are deferred: each command returns a `pendingComment` and the batch
 * inserts them all in one `Word.run` after the loop (Word lays comments out in
 * the background, which stalls the next host read).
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
  SuggestionApplicationFailure,
} from "../../domain/DocumentApplication.types";
import type { ProgressCallback } from "../../domain/pipeline/PipelineEvents.types";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";
import { applySuggestionObservability } from "../observability/ConsoleApplySuggestionObservabilityAdapter";
import { ApplySuggestionCommand } from "./ApplySuggestionCommand";
import type {
  ApplySuggestionCommandResult,
  PendingStylisticComment,
} from "./ApplySuggestionCommand.types";
import { PendingCommentExecutor } from "./apply-comments/PendingCommentExecutor";
import type { PendingCommentInserter } from "./apply-comments/PendingCommentExecutor.types";
import {
  areComparableSnapshotHints,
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

  private readonly pendingCommentInserter: PendingCommentInserter;

  constructor(private readonly deps: BatchApplyDependencies) {
    this.pendingCommentInserter = deps.pendingCommentInserter ?? new PendingCommentExecutor();
  }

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
      };
    }

    let pendingSuggestions = await this.sortByDocumentPosition([...suggestions]);
    applySuggestionObservability.logPreparedApplicationOrder(pendingSuggestions);

    const failedSuggestions: SuggestionApplicationFailure[] = [];
    let successCount = 0;
    let trackChangesPrepared = false;
    let trackChangesActivatedForBatch = false;
    let latestMutationPatch: CommandResult["mutationPatch"];
    const rebasedContexts = new Map<string, string>();
    const appliedIds: string[] = [];
    const pendingComments: PendingStylisticComment[] = [];

    while (pendingSuggestions.length > 0) {
      for (const suggestion of pendingSuggestions) {
        await this.reseedSuggestionHintFromLatestPatch(suggestion, latestMutationPatch);
      }

      if (
        pendingSuggestions.every(
          (pendingSuggestion) =>
            pendingSuggestion.positionHint?.source === "snapshot" &&
            pendingSuggestion.positionHint.snapshotVersion ===
              pendingSuggestions[0]?.positionHint?.snapshotVersion &&
            pendingSuggestion.positionHint.paragraphId ===
              pendingSuggestions[0]?.positionHint?.paragraphId
        )
      ) {
        pendingSuggestions = await this.sortByDocumentPosition(pendingSuggestions);
      }
      const suggestion = pendingSuggestions.shift();
      if (!suggestion) {
        break;
      }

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

      this.rebasePendingSnapshotHints(pendingSuggestions, suggestion, commandResult);

      if (commandResult.success && commandResult.mutationPatch) {
        latestMutationPatch = commandResult.mutationPatch;
        rebasePendingContexts(
          pendingSuggestions,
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

    await this.insertPendingComments(pendingComments);

    const pendingAfter = await this.deps.getDocumentReviewState();

    return {
      successCount,
      failedSuggestions,
      pendingAfter,
      documentState: this.deps.deriveDocumentState(pendingAfter),
      trackChangesActivatedForBatch,
    };
  }

  // -------------------------------------------------------------------------
  // Internal helpers
  // -------------------------------------------------------------------------

  /**
   * Sorts suggestions by snapshot-derived document position when available,
   * otherwise by where each context sits in the document text, falling back to
   * reverse array order only when that text cannot be read.
   */
  private async sortByDocumentPosition(suggestions: Suggestion[]): Promise<Suggestion[]> {
    if (suggestions.length <= 1) return suggestions;

    const firstHint = suggestions[0]?.positionHint;
    const allHaveComparableSnapshotHints = suggestions.every((suggestion) =>
      areComparableSnapshotHints(firstHint, suggestion.positionHint)
    );

    if (allHaveComparableSnapshotHints) {
      return [...suggestions].sort((left, right) => {
        const leftRequiresReread = left.positionHint?.requiresLocalReread === true;
        const rightRequiresReread = right.positionHint?.requiresLocalReread === true;

        if (leftRequiresReread !== rightRequiresReread) {
          return leftRequiresReread ? 1 : -1;
        }

        const endDifference = (right.positionHint?.end ?? 0) - (left.positionHint?.end ?? 0);

        if (endDifference !== 0) {
          return endDifference;
        }

        return (right.positionHint?.start ?? 0) - (left.positionHint?.start ?? 0);
      });
    }

    return this.sortByContextPosition(suggestions);
  }

  /** Orders hintless suggestions by context position in the current document text. */
  private async sortByContextPosition(suggestions: Suggestion[]): Promise<Suggestion[]> {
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

  /** Keeps the deferred comment of a successful command for the end-of-batch insertion. */
  private collectPendingComment(
    commandResult: ApplySuggestionCommandResult,
    pendingComments: PendingStylisticComment[]
  ): void {
    if (commandResult.success && commandResult.pendingComment) {
      pendingComments.push(commandResult.pendingComment);
    }
  }

  /**
   * Inserts every deferred comment once, after the last mutation and before the
   * next host read, so Word lays comments out a single time for the batch.
   * Never throws: a missing comment must not fail an applied suggestion.
   */
  private async insertPendingComments(comments: PendingStylisticComment[]): Promise<void> {
    if (comments.length === 0) {
      return;
    }

    try {
      await this.pendingCommentInserter.insertAll(comments);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      console.warn(`⚠️ [BatchApplyOrchestrator] Comment insertion failed: ${message}`);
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

  /** Applies a minimal delta rebase to later snapshot hints after a successful patch. */
  private rebasePendingSnapshotHints(
    suggestions: Suggestion[],
    appliedSuggestion: Suggestion,
    commandResult: CommandResult
  ): void {
    const patch = commandResult.mutationPatch;
    if (!commandResult.success || !patch || patch.deltaLength === 0) {
      return;
    }

    const appliedHint = appliedSuggestion.positionHint;
    if (appliedHint?.source !== "snapshot") {
      return;
    }

    for (const suggestion of suggestions) {
      if (suggestion.id === appliedSuggestion.id) {
        continue;
      }

      const hint = suggestion.positionHint;
      if (hint?.source !== "snapshot") {
        continue;
      }

      if (!areComparableSnapshotHints(appliedHint, hint)) {
        suggestion.positionHint = {
          ...hint,
          requiresLocalReread: true,
        };
        continue;
      }

      if (hint.end > appliedHint.start && hint.start < appliedHint.end) {
        suggestion.positionHint = {
          ...hint,
          requiresLocalReread: true,
        };
        continue;
      }

      if (hint.start >= appliedHint.end) {
        suggestion.positionHint = {
          ...hint,
          start: hint.start + patch.deltaLength,
          end: hint.end + patch.deltaLength,
        };
      }
    }
  }

  /** Reseeds one reread-required snapshot hint from the latest localized patch when possible. */
  private async reseedSuggestionHintFromLatestPatch(
    suggestion: Suggestion,
    patch: CommandResult["mutationPatch"]
  ): Promise<void> {
    const hint = suggestion.positionHint;
    if (hint?.source !== "snapshot" || hint.requiresLocalReread !== true) {
      return;
    }

    if (!patch) {
      return;
    }

    const reseededStart = patch.updatedText.indexOf(suggestion.anchor);
    if (reseededStart < 0) {
      if (!this.deps.rereadSuggestionPositionHint) {
        return;
      }

      const refreshedHint = await this.deps.rereadSuggestionPositionHint(suggestion, patch);
      if (!refreshedHint) {
        return;
      }

      suggestion.positionHint = {
        ...refreshedHint,
        snapshotVersion: refreshedHint.snapshotVersion,
        paragraphId: refreshedHint.paragraphId,
        requiresLocalReread: false,
      };
      return;
    }

    suggestion.positionHint = {
      ...hint,
      start: reseededStart,
      end: reseededStart + suggestion.anchor.length,
      snapshotVersion: patch.snapshotVersion,
      paragraphId: patch.paragraphId,
      requiresLocalReread: false,
    };
  }
}
