import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import { SuggestionTextRangeLocator } from "../location/SuggestionTextRangeLocator";
import type { SuggestionTextLocation } from "../location/SuggestionTextRangeLocator.types";
import type { TextLocator } from "../WordTextLocatorContext.types";

/**
 * Resolves the live Word range for the suggestion anchor.
 */
export class ApplySuggestionAnchorResolver {
  private readonly textRangeLocator: SuggestionTextRangeLocator;

  constructor(
    private readonly suggestion: Suggestion,
    textLocator: TextLocator,
    private readonly commandId: string,
    private readonly rebasedContext?: string
  ) {
    this.textRangeLocator = new SuggestionTextRangeLocator(textLocator);
  }

  /**
   * Resolves the exact anchor range by first locating the surrounding context,
   * then searching the anchor within that context range. When that context
   * misses, the context rebased after an earlier change of the batch is tried.
   * A miss carries the diagnosis of which stage failed.
   */
  async resolveAnchorRange(
    context: Word.RequestContext,
    body: Word.Body
  ): Promise<SuggestionTextLocation> {
    return this.textRangeLocator.locateAnchorInContextWithDiagnosis(
      context,
      body,
      this.suggestion,
      {
        commandId: this.commandId,
        logPrefix: "🔬 [ApplySuggestionCommand]",
        rebasedContext: this.rebasedContext,
      }
    );
  }
}
