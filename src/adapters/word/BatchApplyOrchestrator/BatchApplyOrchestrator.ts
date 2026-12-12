/**
 * BatchApplyOrchestrator — applies a batch of addressed suggestions as review
 * artifacts in Word.
 *
 * The batch runs one `Word.run` per paragraph. Inside it every target of the
 * paragraph is bound to its exact range before any of them is changed, and
 * then each is applied, the last one in the paragraph first. Nothing is
 * searched outside the paragraph, and no paragraph depends on another, so the
 * order of the paragraphs does not matter.
 *
 * Comments are deferred: each command returns a `pendingComment` and the batch
 * returns them all in `pendingComments` without inserting them. Word lays
 * comments out in the background and the next host read waits for it, so the
 * caller inserts them after it has shown the results
 * (`IDocumentPort.insertPendingComments`).
 *
 * A failure of one suggestion never stops the others (partial success).
 *
 * @module BatchApplyOrchestrator
 */

import type {
  AddressedSuggestion,
  DocumentSnapshot,
  SnapshotParagraph,
} from "../../../domain/addressing/DocumentSnapshot.types";
import type {
  ApplySuggestionsResult,
  PendingSuggestionComment,
  SuggestionApplicationFailure,
} from "../../../domain/DocumentApplication.types";
import type {
  ProgressCallback,
  SuggestionMarkingCallback,
} from "../../../domain/pipeline/PipelineEvents";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import { stringifyUnknownError } from "../../../infrastructure/errors/UnknownError.helpers";
import { ApplySuggestionCommand } from "../ApplySuggestionCommand";
import type { ApplySuggestionCommandResult } from "../ApplySuggestionCommand";
import { isTrackChange } from "./BatchApplyOrchestrator.helpers";
import type { BatchApplyDependencies } from "./BatchApplyOrchestrator.types";
import { ParagraphTargetLocator } from "../location/ParagraphTargetLocator";

/**
 * Orchestrates batch suggestion application.
 *
 * Usage:
 * ```ts
 * const orchestrator = new BatchApplyOrchestrator(dependencies);
 * const result = await orchestrator.run(targets, snapshot, onProgress);
 * ```
 */
export class BatchApplyOrchestrator {
  private readonly targetLocator = new ParagraphTargetLocator();

  constructor(private readonly deps: BatchApplyDependencies) {}

  /** Applies the addressed suggestions, returning an aggregate result. */
  async run(
    targets: AddressedSuggestion[],
    snapshot: DocumentSnapshot,
    onProgress?: ProgressCallback,
    onMarking?: SuggestionMarkingCallback
  ): Promise<ApplySuggestionsResult> {
    console.log(`📝 [BatchApplyOrchestrator] applySuggestions: ${targets.length} sugerencias`);

    const failedSuggestions: SuggestionApplicationFailure[] = [];
    const pendingComments: PendingSuggestionComment[] = [];
    const appliedIds: string[] = [];
    let trackChangesActivatedForBatch = false;
    let trackChangesPrepared = false;
    let announced = 0;
    const announceMarking = (suggestion: Suggestion): void => {
      announced += 1;
      onMarking?.({ suggestion, position: announced, total: targets.length });
    };

    for (const [paragraph, paragraphTargets] of this.groupByParagraph(targets, snapshot)) {
      if (!trackChangesPrepared && paragraphTargets.some(isTrackChange)) {
        trackChangesActivatedForBatch = await this.deps.ensureTrackChangesActive();
        trackChangesPrepared = true;
      }

      // Last in the paragraph first: a change never moves a target still to be applied.
      const lastFirst = [...paragraphTargets].sort(
        (left, right) => right.address.offset - left.address.offset
      );
      const results = await this.applyParagraph(paragraph, lastFirst, announceMarking);
      for (const target of lastFirst) {
        const id = target.suggestion.id;
        const result = results.get(id);
        if (result?.success) {
          console.log(`✅ [BatchApplyOrchestrator] "${id}" aplicada`);
          appliedIds.push(id);
          pendingComments.push(...(result.pendingComment ? [result.pendingComment] : []));
        } else {
          failedSuggestions.push(this.toFailure(target, result, appliedIds));
        }
        const completed = appliedIds.length + failedSuggestions.length;
        onProgress?.(
          "applying",
          completed,
          targets.length,
          `Aplicando sugerencia ${completed} de ${targets.length}...`
        );
      }
    }

    console.log(
      `📝 [BatchApplyOrchestrator] Completado: ${appliedIds.length} éxitos, ${failedSuggestions.length} fallos`
    );
    const pendingAfter = await this.deps.getDocumentReviewState();
    return {
      successCount: appliedIds.length,
      failedSuggestions,
      pendingAfter,
      documentState: this.deps.deriveDocumentState(pendingAfter),
      trackChangesActivatedForBatch,
      pendingComments,
    };
  }

  /** Describes a target that was not applied, with what the batch had applied before it. */
  private toFailure(
    target: AddressedSuggestion,
    result: ApplySuggestionCommandResult | undefined,
    appliedIds: string[]
  ): SuggestionApplicationFailure {
    const message = result?.error ?? "Error desconocido al aplicar sugerencia";
    console.warn(`⚠️ [BatchApplyOrchestrator] "${target.suggestion.id}" falló: ${message}`);
    return {
      suggestion: target.suggestion,
      reason: result?.failureReason ?? "command-error",
      message,
      ...(appliedIds.length > 0 ? { appliedBefore: [...appliedIds] } : {}),
    };
  }

  /** Groups the targets by their paragraph, in the order paragraphs first appear. */
  private groupByParagraph(
    targets: AddressedSuggestion[],
    snapshot: DocumentSnapshot
  ): Array<[SnapshotParagraph, AddressedSuggestion[]]> {
    const paragraphs = new Map(snapshot.paragraphs.map((paragraph) => [paragraph.key, paragraph]));
    const groups = new Map<string, [SnapshotParagraph, AddressedSuggestion[]]>();
    for (const target of targets) {
      const paragraph = paragraphs.get(target.address.paragraphKey);
      if (!paragraph) {
        throw new Error(
          `Suggestion "${target.suggestion.id}" is addressed to a paragraph outside its snapshot.`
        );
      }
      const group = groups.get(paragraph.key) ?? [paragraph, []];
      group[1].push(target);
      groups.set(paragraph.key, group);
    }
    return [...groups.values()];
  }

  /**
   * Binds every target of one paragraph and then applies them, in the order
   * given, in one `Word.run`. A target Word fails on gets its error; when the run itself
   * fails, every target that has no result yet gets that error.
   */
  private async applyParagraph(
    paragraph: SnapshotParagraph,
    targets: AddressedSuggestion[],
    announceMarking: (suggestion: Suggestion) => void
  ): Promise<Map<string, ApplySuggestionCommandResult>> {
    const results = new Map<string, ApplySuggestionCommandResult>();
    const fail = (id: string, error: unknown): void => {
      results.set(id, { success: false, commandId: id, error: stringifyUnknownError(error) });
    };

    try {
      await Word.run(async (context) => {
        const bound = await this.targetLocator.bind(context, paragraph, targets);
        for (const { target, range, failure } of bound) {
          const id = target.suggestion.id;
          if (failure) {
            results.set(id, {
              success: false,
              commandId: id,
              error: failure.message,
              failureReason: failure.reason,
            });
            continue;
          }
          announceMarking(target.suggestion);
          try {
            results.set(id, await new ApplySuggestionCommand(target).applyAt(context, range));
          } catch (error) {
            fail(id, error);
          }
        }
      });
    } catch (error) {
      for (const target of targets) {
        if (!results.has(target.suggestion.id)) {
          fail(target.suggestion.id, error);
        }
      }
    }
    return results;
  }
}
