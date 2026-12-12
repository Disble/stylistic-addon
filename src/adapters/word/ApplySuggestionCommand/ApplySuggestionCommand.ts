/**
 * ApplySuggestionCommand — Command pattern for applying one Word suggestion.
 *
 * Applies one addressed suggestion at the exact range it was bound to, as a
 * native Word review artifact. It locates nothing and owns no `Word.run`: the
 * batch binds every target of a paragraph first and then calls `applyAt`.
 *
 * For a `track-change` suggestion it:
 * 1. Creates or reuses the operational wrapper around the range, without
 *    changing Track Changes state.
 * 2. Checks that the wrapper holds exactly the target text.
 * 3. Makes the change of its subtype:
 *    - replace: `range.insertText(suggestedText, replace)` and isolate the
 *      current inserted side,
 *    - delete-only: `range.insertText("", replace)` and annotate the wrapper
 *      range because Word can expose an empty mutation range,
 *    - formatting: decode backend markdown and mutate `range.font` instead of
 *      inserting literal asterisks.
 * 4. Wraps the subtype-specific annotation range in a ContentControl tagged
 *    `stylistic:{type}:{id}`.
 *
 * It does NOT insert the comment: Word lays comments out in the background and
 * stalls the next host read, so the result carries a `pendingComment`
 * (category + justification content and that content-control tag). The batch
 * returns them all, and the task pane inserts them after it has shown the
 * results.
 *
 * This command intentionally does NOT own Track Changes lifecycle policy.
 * Global document review state is coordinated by the workflow/document layer;
 * apply-time wrapper creation must not temporarily disable Track Changes.
 *
 * @module ApplySuggestionCommand
 */

import type { AddressedSuggestion } from "../../../domain/addressing/DocumentSnapshot.types";
import type { PendingSuggestionComment } from "../../../domain/DocumentApplication.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import { STYLISTIC_TAG_PREFIX } from "../../../infrastructure/config";
import { applySuggestionObservability } from "../../observability/ConsoleApplySuggestionObservabilityAdapter";
import { ApplySuggestionIdentityBuilder } from "../apply-suggestion/ApplySuggestionIdentityBuilder";
import { ApplySuggestionOperationalWrapperResolver } from "../apply-suggestion/ApplySuggestionOperationalWrapperResolver";
import { ApplySuggestionReplaceRangeResolver } from "../apply-suggestion/ApplySuggestionReplaceRangeResolver";
import type { TrackChangeSubtypeResolution } from "../apply-suggestion/TrackChangeSubtypeResolver";
import { TrackChangeSubtypeResolver } from "../apply-suggestion/TrackChangeSubtypeResolver";
import {
  COVERED_BY_CONTENT_CONTROL_MESSAGE,
  INSERTED_TEXT_NOT_ISOLATED_MESSAGE,
  WRAPPER_TEXT_MISMATCH_MESSAGE,
} from "./ApplySuggestionCommand.constants";
import { buildStylisticCommentContent } from "../StylisticCommentBuilder";
import type { ApplySuggestionCommandResult } from "./ApplySuggestionCommand.types";

/** Applies one addressed `Suggestion` at its bound range. */
export class ApplySuggestionCommand {
  readonly id: string;
  private readonly suggestion: Suggestion;
  private readonly identityBuilder = new ApplySuggestionIdentityBuilder();
  private readonly subtypeResolver = new TrackChangeSubtypeResolver();
  private readonly replaceRangeResolver: ApplySuggestionReplaceRangeResolver;
  private readonly operationalWrapperResolver: ApplySuggestionOperationalWrapperResolver;

  constructor(private readonly target: AddressedSuggestion) {
    this.suggestion = target.suggestion;
    this.id = this.suggestion.id;
    this.replaceRangeResolver = new ApplySuggestionReplaceRangeResolver(this.suggestion, this.id);
    this.operationalWrapperResolver = new ApplySuggestionOperationalWrapperResolver(
      this.suggestion,
      this.identityBuilder
    );
  }

  /**
   * Materializes the suggestion at `range`, which must be exactly its target.
   * Returns `{ success: false }` when the suggestion cannot be applied there;
   * Word errors are thrown to the caller.
   */
  async applyAt(
    context: Word.RequestContext,
    range: Word.Range
  ): Promise<ApplySuggestionCommandResult> {
    console.log(
      `🔍 [ApplySuggestionCommand] "${this.id}": "${this.target.targetText.substring(0, 40)}" → "${(this.suggestion.suggestedText ?? "").substring(0, 40)}"`
    );
    if (this.suggestion.type === "comment-only") {
      return this.applyCommentOnly(context, range);
    }

    const wrapperResolution = await this.operationalWrapperResolver.resolveOperationalWrapper(
      context,
      range
    );
    if (wrapperResolution.kind === "error") {
      return this.fail(wrapperResolution.error, "covered-by-existing-cc");
    }

    // Word can wrap less than the range it was given (a target that ends in
    // spaces). Accept and reject act on the wrapper, so the change is made only
    // when the wrapper holds the whole target.
    const wrapper = wrapperResolution.wrapper;
    wrapper.load("text");
    await context.sync();
    if (wrapper.text !== this.target.targetText) {
      if (wrapperResolution.created) {
        wrapper.delete(true);
        await context.sync();
      }
      return this.fail(WRAPPER_TEXT_MISMATCH_MESSAGE);
    }

    const subtypeResolution = this.subtypeResolver.resolve(this.suggestion);
    const annotationRange = await this.applyNativeTrackChangeMutation(
      context,
      range,
      wrapper.getRange(),
      subtypeResolution
    );
    if (!annotationRange) {
      applySuggestionObservability.warnPostMutationIsolationFailure(this.id);
      return this.fail(INSERTED_TEXT_NOT_ISOLATED_MESSAGE);
    }

    await this.annotate(context, annotationRange);
    return this.succeed("insertado exitosamente");
  }

  /**
   * Comment-only path: tags the range so the comment can be attached later,
   * with no tracked change. A range inside another Stylistic control is refused.
   */
  private async applyCommentOnly(
    context: Word.RequestContext,
    range: Word.Range
  ): Promise<ApplySuggestionCommandResult> {
    const parentControl = range.parentContentControlOrNullObject;
    parentControl.load("tag");
    await context.sync();
    if (!parentControl.isNullObject && (parentControl.tag ?? "").startsWith(STYLISTIC_TAG_PREFIX)) {
      return this.fail(COVERED_BY_CONTENT_CONTROL_MESSAGE, "covered-by-existing-cc");
    }

    await this.annotate(context, range);
    return this.succeed("comment-only insertado exitosamente");
  }

  /** Logs the outcome and builds the successful command result. */
  private succeed(outcome: string): ApplySuggestionCommandResult {
    console.log(`✅ [ApplySuggestionCommand] "${this.id}": ${outcome}`);
    return { success: true, commandId: this.id, pendingComment: this.buildPendingComment() };
  }

  /** Wraps the range in the hidden control that carries the suggestion's identity. */
  private async annotate(context: Word.RequestContext, range: Word.Range): Promise<void> {
    const control = range.insertContentControl();
    control.tag = this.identityBuilder.buildSuggestionTag(this.suggestion);
    control.title = this.identityBuilder.buildContentControlTitle(this.suggestion);
    control.appearance = "Hidden";
    control.cannotDelete = false;
    await context.sync();
  }

  /** Builds the failed result of this command. */
  private fail(
    error: string,
    failureReason?: ApplySuggestionCommandResult["failureReason"]
  ): ApplySuggestionCommandResult {
    console.warn(`⚠️ [ApplySuggestionCommand] "${this.id}": ${error}`);
    return {
      success: false,
      commandId: this.id,
      error,
      ...(failureReason ? { failureReason } : {}),
    };
  }

  /** The comment the batch inserts later on the content control created here. */
  private buildPendingComment(): PendingSuggestionComment {
    return {
      suggestionId: this.id,
      tag: this.identityBuilder.buildSuggestionTag(this.suggestion),
      content: buildStylisticCommentContent(
        this.suggestion.category,
        this.suggestion.justification
      ),
    };
  }

  /**
   * Applies the concrete native Word mutation for the resolved subtype and
   * returns the range that must receive comment + metadata annotation.
   *
   * Delete-only and formatting are intentionally not forced through the replace
   * current-side resolver. Real Word evidence showed delete-only can leave an
   * empty mutation range, while formatting leaves text unchanged and exposes a
   * `Formatted` tracked change through the operational wrapper.
   */
  private async applyNativeTrackChangeMutation(
    context: Word.RequestContext,
    mutationRange: Word.Range,
    wrapperRange: Word.Range,
    subtypeResolution: TrackChangeSubtypeResolution
  ): Promise<Word.Range | null> {
    if (subtypeResolution.subtype === "formatting") {
      if (!subtypeResolution.formatting) {
        return null;
      }

      if (subtypeResolution.formatting.kind === "italic") {
        mutationRange.font.italic = true;
      } else {
        mutationRange.font.bold = true;
      }
      await context.sync();
      return mutationRange;
    }

    const insertedRange = mutationRange.insertText(
      this.suggestion.suggestedText ?? "",
      Word.InsertLocation.replace
    );
    applySuggestionObservability.logInsertTextIssued(this.id);

    if (subtypeResolution.subtype === "delete-only") {
      return wrapperRange;
    }

    return this.replaceRangeResolver.resolveReplaceAnnotationRange(context, insertedRange);
  }
}
