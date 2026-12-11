import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import type { TextLocator } from "../WordTextLocatorContext.types";

/**
 * Finds a suggestion's anchor in the document by its text, without changing
 * anything. It is navigation's read-only fallback for a card that has no
 * artifact in the document; applying never uses it.
 */
export class SuggestionTextRangeLocator {
  constructor(private readonly textLocator: TextLocator) {}

  /**
   * Locates the context in the body and then the anchor inside it. Returns
   * `null` when either is not found; the anchor is never searched outside the
   * located context.
   */
  async locateAnchorInContext(
    context: Word.RequestContext,
    body: Word.Body,
    suggestion: Suggestion
  ): Promise<Word.Range | null> {
    const contextRange = await this.textLocator.locate({
      context,
      container: body,
      searchText: suggestion.context,
    });
    if (!contextRange) {
      return null;
    }

    return this.textLocator.locate({
      context,
      container: contextRange,
      searchText: suggestion.anchor,
    });
  }
}
