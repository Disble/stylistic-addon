/**
 * ApplySuggestionCommand — Command pattern for applying one Word suggestion.
 *
 * Encapsulates the complete logic for applying a single `Suggestion` as a
 * native Word review artifact with an embedded justification comment.
 *
 * Each command:
 * 1. Searches the document for the original text (case-sensitive).
 * 2. For native `track-change` suggestions, creates or reuses an operational
 *    wrapper without changing Track Changes state.
 * 3. Resolves the concrete Track Changes subtype:
 *    - replace: `range.insertText(suggestedText, replace)` and isolate the
 *      current inserted side,
 *    - delete-only: `range.insertText("", replace)` and annotate the wrapper
 *      range because Word can expose an empty mutation range,
 *    - formatting: decode backend markdown and mutate `range.font` instead of
 *      inserting literal asterisks.
 * 4. Wraps the subtype-specific annotation range in a ContentControl tagged
 *    `stylistic:{type}:{id}`.
 * 5. Does NOT insert the comment: Word lays comments out in the background and
 *    stalls the next host read, so the result carries a `pendingComment`
 *    (category + justification content and that content-control tag). The
 *    batch returns them all, and the task pane inserts them in one batch
 *    after it has shown the results.
 *
 * Each suggestion runs in its own `Word.run` context (per-suggestion isolation)
 * to avoid stale ranges after insertions shift document positions.
 *
 * This command intentionally does NOT own Track Changes lifecycle policy.
 * Global document review state is coordinated by the workflow/document layer;
 * apply-time wrapper creation must not temporarily disable Track Changes.
 *
 * @module ApplySuggestionCommand
 */

import type { PendingSuggestionComment } from "../../domain/DocumentApplication.types";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";
import { applySuggestionObservability } from "../observability/ConsoleApplySuggestionObservabilityAdapter";
import { ApplySuggestionAnchorResolver } from "./apply-suggestion/ApplySuggestionAnchorResolver";
import { ApplySuggestionIdentityBuilder } from "./apply-suggestion/ApplySuggestionIdentityBuilder";
import { ApplySuggestionMutationPatchBuilder } from "./apply-suggestion/ApplySuggestionMutationPatchBuilder";
import { ApplySuggestionOperationalWrapperResolver } from "./apply-suggestion/ApplySuggestionOperationalWrapperResolver";
import { ApplySuggestionReplaceRangeResolver } from "./apply-suggestion/ApplySuggestionReplaceRangeResolver";
import type { TrackChangeSubtypeResolution } from "./apply-suggestion/TrackChangeSubtypeResolver.types";
import { TrackChangeSubtypeResolver } from "./apply-suggestion/TrackChangeSubtypeResolver";
import { buildStylisticCommentContent } from "./StylisticCommentBuilder";
import type {
  ApplySuggestionCommandOptions,
  ApplySuggestionCommandResult,
} from "./ApplySuggestionCommand.types";
import type { TextLocator } from "./WordTextLocatorContext.types";

/**
 * A Command that applies one `Suggestion` as a tracked change in Word.
 *
 * Implements `DocumentCommand` from `domain/types.ts`.
 */
export class ApplySuggestionCommand {
  readonly id: string;
  readonly description: string;
  private readonly identityBuilder: ApplySuggestionIdentityBuilder;
  private readonly mutationPatchBuilder: ApplySuggestionMutationPatchBuilder;
  private readonly anchorResolver: ApplySuggestionAnchorResolver;
  private readonly replaceRangeResolver: ApplySuggestionReplaceRangeResolver;
  private readonly operationalWrapperResolver: ApplySuggestionOperationalWrapperResolver;
  private readonly subtypeResolver: TrackChangeSubtypeResolver;

  constructor(
    private readonly suggestion: Suggestion,
    private readonly textLocator: TextLocator,
    options: ApplySuggestionCommandOptions = {}
  ) {
    this.id = suggestion.id;
    this.description = `Apply suggestion [${suggestion.type}]: "${suggestion.anchor.substring(0, 40)}" → "${(suggestion.suggestedText ?? "").substring(0, 40)}"`;
    this.identityBuilder = new ApplySuggestionIdentityBuilder();
    this.mutationPatchBuilder = new ApplySuggestionMutationPatchBuilder();
    this.subtypeResolver = new TrackChangeSubtypeResolver();
    this.anchorResolver = new ApplySuggestionAnchorResolver(
      suggestion,
      this.textLocator,
      this.id,
      options.rebasedContext
    );
    this.replaceRangeResolver = new ApplySuggestionReplaceRangeResolver(
      suggestion,
      this.textLocator,
      this.id
    );
    this.operationalWrapperResolver = new ApplySuggestionOperationalWrapperResolver(
      suggestion,
      this.textLocator,
      this.identityBuilder
    );
  }

  /**
   * Executes the command: searches for the anchor within its context and
   * materializes it as the correct Word review artifact.
   *
   * Returns `{ success: false }` for recoverable application failures such as
   * missing anchor text, missing search matches, or Office insertion errors.
   */
  async execute(): Promise<ApplySuggestionCommandResult> {
    console.log(
      `🔍 [ApplySuggestionCommand] "${this.id}": "${this.suggestion.anchor.substring(0, 40)}" → "${(this.suggestion.suggestedText ?? "").substring(0, 40)}"`
    );

    if (this.suggestion.type === "comment-only") {
      return this.executeCommentOnly();
    }

    const changeType = this.mutationPatchBuilder.classifyChange(this.suggestion);
    const subtypeResolution = this.subtypeResolver.resolve(this.suggestion);

    if (subtypeResolution.subtype === "insert" || changeType === "insert") {
      console.warn(`⚠️ [ApplySuggestionCommand] "${this.id}": inserción sin texto ancla`);
      return {
        success: false,
        commandId: this.id,
        error: "Insert-only suggestions require anchor text",
      };
    }

    try {
      return await Word.run(async (context) => {
        const body = context.document.body;
        const location = await this.anchorResolver.resolveAnchorRange(context, body);
        if (!location.range) {
          console.warn(`🔍 [ApplySuggestionCommand] "${this.id}": anchor no encontrado`);
          return {
            success: false,
            commandId: this.id,
            error: "Anchor no encontrado en el contexto",
            locateFailure: location.failure,
          };
        }
        const range = location.range;

        const operationalWrapperResult =
          await this.operationalWrapperResolver.resolveOperationalWrapper(context, range);

        if (operationalWrapperResult.kind === "error") {
          console.log(
            `♻️ [ApplySuggestionCommand] "${this.id}": CC existente detectado — covered-by-existing-cc abort before mutation`
          );
          return {
            success: false,
            commandId: this.id,
            error: operationalWrapperResult.error,
          };
        }

        const containingParagraph = range.paragraphs.getFirst().getRange("Whole");
        containingParagraph.load("text");
        const shouldReadTrackingMode = subtypeResolution.subtype === "replace";
        if (shouldReadTrackingMode) {
          context.document.load("changeTrackingMode");
        }
        await context.sync();
        const preMutationTrackingMode = shouldReadTrackingMode
          ? context.document.changeTrackingMode
          : "not-read";

        console.log(
          `📄 [ApplySuggestionCommand] "${this.id}": insertando TC nativo (tipo: ${changeType})`
        );
        const containingParagraphText = containingParagraph.text;

        applySuggestionObservability.logPreMutationScope(this.id, {
          changeType: subtypeResolution.subtype,
          changeTrackingMode: preMutationTrackingMode,
          anchor: this.suggestion.anchor,
          suggestedText: this.suggestion.suggestedText ?? "",
          paragraphLength: containingParagraphText.length,
          paragraphPreview: containingParagraphText.substring(0, 180),
        });

        const operationalWrapper = operationalWrapperResult.wrapper;
        const mutationRange = operationalWrapper
          ? await this.operationalWrapperResolver.resolveAnchorInsideWrapper(
              context,
              operationalWrapper
            )
          : range;

        if (!mutationRange) {
          return {
            success: false,
            commandId: this.id,
            error: "No se pudo re-localizar el anchor dentro del wrapper operacional",
          };
        }

        applySuggestionObservability.logMutationTargetResolved(this.id, {
          usesOperationalWrapper: operationalWrapper !== null,
          insertLocation: "replace",
        });

        const annotationRange = await this.applyNativeTrackChangeMutation(
          context,
          mutationRange,
          operationalWrapper.getRange(),
          subtypeResolution
        );

        if (!annotationRange) {
          applySuggestionObservability.warnPostMutationIsolationFailure(this.id);
          return {
            success: false,
            commandId: this.id,
            error: "No se pudo aislar el texto insertado de la sugerencia",
          };
        }

        const cc = annotationRange.insertContentControl();
        cc.tag = this.identityBuilder.buildSuggestionTag(this.suggestion);
        cc.title = this.identityBuilder.buildContentControlTitle(this.suggestion);
        cc.appearance = "Hidden";
        cc.cannotDelete = false;
        await context.sync();

        console.log(`✅ [ApplySuggestionCommand] "${this.id}": insertado exitosamente`);

        if (subtypeResolution.subtype === "formatting") {
          return {
            success: true,
            commandId: this.id,
            mutationPatch: undefined,
            pendingComment: this.buildPendingComment(),
          };
        }

        const mutationPatch = this.mutationPatchBuilder.buildApplyMutationPatch(
          this.suggestion,
          containingParagraphText,
          await this.readParagraphAfterMutation(context, containingParagraph)
        );

        return {
          success: true,
          commandId: this.id,
          mutationPatch,
          pendingComment: this.buildPendingComment(),
        };
      });
    } catch (error) {
      const message = this.mutationPatchBuilder.stringifyUnknownError(error);
      console.warn(`⚠️ [ApplySuggestionCommand] "${this.id}": ${message}`);
      return { success: false, commandId: this.id, error: message };
    }
  }

  /**
   * Executes the comment-only path: locates the anchor within its context and
   * inserts a Word comment at that range with NO tracked change markup.
   *
   * changeTrackingMode is NOT read or modified in this path.
   *
   * The search + fallback logic mirrors the track-change path so both paths
   * share the same whitespace-insensitive anchor resolution behaviour.
   */
  private async executeCommentOnly(): Promise<ApplySuggestionCommandResult> {
    try {
      return await Word.run(async (context) => {
        const body = context.document.body;
        const location = await this.anchorResolver.resolveAnchorRange(context, body);
        if (!location.range) {
          console.warn(
            `🔍 [ApplySuggestionCommand] "${this.id}": anchor no encontrado (comment-only)`
          );
          return {
            success: false,
            commandId: this.id,
            error: "Anchor no encontrado en el contexto",
            locateFailure: location.failure,
          };
        }
        let range = location.range;

        const parentCC = range.parentContentControlOrNullObject;
        parentCC.load("tag");
        await context.sync();

        const existingTag = parentCC.isNullObject ? "" : (parentCC.tag ?? "");
        const isAlreadyCovered =
          existingTag.startsWith("stylistic:") || /^chunk\d+-\d+$/.test(existingTag);

        if (isAlreadyCovered) {
          console.log(
            `♻️ [ApplySuggestionCommand] "${this.id}": CC existente detectado (comment-only) — eliminando wrapper y reinsertando`
          );
          parentCC.delete(true);
          await context.sync();

          const relocation = await this.anchorResolver.resolveAnchorRange(context, body);
          if (!relocation.range) {
            console.warn(
              `🔍 [ApplySuggestionCommand] "${this.id}": anchor no encontrado tras eliminar CC existente (comment-only)`
            );
            return {
              success: false,
              commandId: this.id,
              error: "Anchor no encontrado en el contexto",
              locateFailure: relocation.failure,
            };
          }
          range = relocation.range;
        }

        console.log(`📄 [ApplySuggestionCommand] "${this.id}": insertando comment-only nativo`);

        const cc = range.insertContentControl();
        cc.tag = this.identityBuilder.buildSuggestionTag(this.suggestion);
        cc.title = this.identityBuilder.buildContentControlTitle(this.suggestion);
        cc.appearance = "Hidden";
        cc.cannotDelete = false;
        await context.sync();

        console.log(
          `✅ [ApplySuggestionCommand] "${this.id}": comment-only insertado exitosamente`
        );

        return {
          success: true,
          commandId: this.id,
          pendingComment: this.buildPendingComment(),
        };
      });
    } catch (error) {
      const message = this.mutationPatchBuilder.stringifyUnknownError(error);
      console.warn(`⚠️ [ApplySuggestionCommand] "${this.id}": ${message}`);
      return { success: false, commandId: this.id, error: message };
    }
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
   * Reads the paragraph as Word exposes it after the mutation, so the batch can
   * rebase pending contexts of the same sentence. The mutation is already
   * committed: a failed read returns `undefined` and never fails the apply.
   */
  private async readParagraphAfterMutation(
    context: Word.RequestContext,
    paragraph: Word.Range
  ): Promise<string | undefined> {
    try {
      paragraph.load("text");
      await context.sync();
      return paragraph.text;
    } catch (error) {
      const message = this.mutationPatchBuilder.stringifyUnknownError(error);
      console.warn(
        `⚠️ [ApplySuggestionCommand] "${this.id}": post-mutation paragraph read failed: ${message}`
      );
      return undefined;
    }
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

    return this.replaceRangeResolver.resolveReplaceAnnotationRange(
      context,
      insertedRange,
      wrapperRange
    );
  }
}
