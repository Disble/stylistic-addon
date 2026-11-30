import type { LocateFailureDiagnosis } from "../../../domain/DocumentApplication.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import type { TextLocator, WordSearchContainer } from "../WordTextLocatorContext.types";
import type {
  SuggestionTextLocation,
  SuggestionTextRangeLocatorOptions,
} from "./SuggestionTextRangeLocator.types";

/**
 * Locates a suggestion anchor inside its surrounding context without mutation.
 *
 * This is the shared textual fallback for workflows that need to localize a
 * suggestion from backend text. It is strict by design: the context must be
 * found before the anchor is searched, and the anchor is searched only inside
 * the localized context or its containing paragraph. It never performs a global
 * body-wide anchor search.
 */
export class SuggestionTextRangeLocator {
  constructor(private readonly textLocator: TextLocator) {}

  /**
   * Resolves the anchor range by first locating context, then anchor within it.
   *
   * Returns `null` when the context cannot be localized or when the anchor cannot
   * be found inside the localized scope. Callers must treat `null` as an unsafe
   * location, not as permission to broaden the search globally.
   */
  async locateAnchorInContext(
    context: Word.RequestContext,
    body: Word.Body,
    suggestion: Suggestion,
    options: SuggestionTextRangeLocatorOptions = {}
  ): Promise<Word.Range | null> {
    const location = await this.resolve(context, body, suggestion, options, false);
    return location.range;
  }

  /**
   * Same strict resolution as `locateAnchorInContext`, but a miss also says
   * which stage failed and what text Word held there. Reading that text is
   * diagnosis only: it happens after the miss and never chooses the range to
   * mutate.
   */
  async locateAnchorInContextWithDiagnosis(
    context: Word.RequestContext,
    body: Word.Body,
    suggestion: Suggestion,
    options: SuggestionTextRangeLocatorOptions = {}
  ): Promise<SuggestionTextLocation> {
    return this.resolve(context, body, suggestion, options, true);
  }

  /**
   * The suggestion's context is not in the body: retries once with the context
   * rebased in this batch, else fails at the `context` stage.
   */
  private async resolveContextMiss(
    context: Word.RequestContext,
    body: Word.Body,
    suggestion: Suggestion,
    options: SuggestionTextRangeLocatorOptions,
    readObservedText: boolean
  ): Promise<SuggestionTextLocation> {
    const { rebasedContext, ...optionsWithoutRebase } = options;
    if (rebasedContext && rebasedContext !== suggestion.context) {
      this.log(options, "context not found — retrying with the context rebased in this batch");
      const rebasedLocation = await this.resolve(
        context,
        body,
        { ...suggestion, context: rebasedContext },
        optionsWithoutRebase,
        readObservedText
      );
      return rebasedLocation.range
        ? rebasedLocation
        : { range: null, failure: { ...rebasedLocation.failure, rebasedContext } };
    }

    this.log(options, "context not found — ambiguous-location abort before action");
    return {
      range: null,
      failure: {
        stage: "context",
        ...(readObservedText
          ? await this.readAnchorParagraphForDiagnosis(context, body, suggestion, options)
          : {}),
      },
    };
  }

  /** Context-then-anchor resolution; `readObservedText` enables the diagnostic read. */
  private async resolve(
    context: Word.RequestContext,
    body: Word.Body,
    suggestion: Suggestion,
    options: SuggestionTextRangeLocatorOptions,
    readObservedText: boolean
  ): Promise<SuggestionTextLocation> {
    const contextRange = await this.textLocator.locate({
      context,
      container: body,
      searchText: suggestion.context,
    });
    if (!contextRange) {
      return this.resolveContextMiss(context, body, suggestion, options, readObservedText);
    }

    contextRange.load("text");
    const containingParagraph = contextRange.paragraphs.getFirst().getRange("Whole");
    containingParagraph.load("text");
    await context.sync();

    const matchText = contextRange.text;
    const containingParagraphText = containingParagraph.text;
    this.log(
      options,
      `contextMatchLen=${matchText.length}, paragraphLen=${containingParagraphText.length}, anchorIndexInMatch=${matchText.indexOf(suggestion.anchor)}, anchorIndexInParagraph=${containingParagraphText.indexOf(suggestion.anchor)}`
    );

    const shouldExpandToParagraph =
      !matchText.includes(suggestion.anchor) && matchText.length < suggestion.context.length - 20;
    const shouldRetryInParagraphAfterMiss =
      !shouldExpandToParagraph &&
      matchText.length < suggestion.context.length - 20 &&
      containingParagraphText.length > matchText.length;

    const searchContainer: WordSearchContainer = shouldExpandToParagraph
      ? containingParagraph
      : contextRange;

    if (shouldExpandToParagraph) {
      this.log(
        options,
        `context match (${matchText.length} chars) does not contain anchor — expanding to paragraph (${containingParagraphText.length} chars)`
      );
    }

    const anchorRange = await this.textLocator.locate({
      context,
      container: searchContainer,
      searchText: suggestion.anchor,
    });

    if (anchorRange) {
      return { range: anchorRange };
    }

    if (!shouldRetryInParagraphAfterMiss) {
      return this.anchorStageMiss(containingParagraphText);
    }

    this.log(
      options,
      `anchor not found inside partial context match (${matchText.length} chars) — retrying in paragraph (${containingParagraphText.length} chars)`
    );

    const paragraphAnchorRange = await this.textLocator.locate({
      context,
      container: containingParagraph,
      searchText: suggestion.anchor,
    });
    return paragraphAnchorRange
      ? { range: paragraphAnchorRange }
      : this.anchorStageMiss(containingParagraphText);
  }

  /** Builds the miss for an anchor absent from its located context. */
  private anchorStageMiss(paragraphText: string): SuggestionTextLocation {
    return { range: null, failure: { stage: "anchor", observedText: paragraphText } };
  }

  /**
   * Reads, for diagnosis only, the paragraph where the anchor appears in the
   * body when the context itself was not found. Never throws: a failed read
   * leaves the diagnosis without observed text.
   */
  private async readAnchorParagraphForDiagnosis(
    context: Word.RequestContext,
    body: Word.Body,
    suggestion: Suggestion,
    options: SuggestionTextRangeLocatorOptions
  ): Promise<Pick<LocateFailureDiagnosis, "observedText" | "observedTextUnavailable">> {
    try {
      const anchorRange = await this.textLocator.locate({
        context,
        container: body,
        searchText: suggestion.anchor,
      });
      if (!anchorRange) {
        return { observedTextUnavailable: "anchor-not-found" };
      }

      const paragraph = anchorRange.paragraphs.getFirst().getRange("Whole");
      paragraph.load("text");
      await context.sync();
      return { observedText: paragraph.text };
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      this.log(options, `diagnosis read failed: ${message}`);
      return { observedTextUnavailable: "read-failed" };
    }
  }

  /** Emits optional diagnostics using the workflow-specific prefix. */
  private log(options: SuggestionTextRangeLocatorOptions, message: string): void {
    if (!options.logPrefix) {
      return;
    }

    const command = options.commandId ? ` "${options.commandId}"` : "";
    console.log(`${options.logPrefix}${command}: ${message}`);
  }
}
