/**
 * WordTextLocatorAdapter — locates text in a Word container (`Word.Body` or
 * `Word.Range`) with Word's own exact search.
 *
 * @module WordTextLocatorAdapter
 */

import { stringifyUnknownError } from "./WordTextLocatorAdapter.helpers";
import type { TextLocator, WordTextLocationRequest } from "./WordTextLocatorContext.types";
import type { WordTextLocationResult } from "./WordTextLocatorAdapter.types";

/** Locates Word ranges with one exact, case-sensitive Word search. */
export class WordTextLocatorAdapter implements TextLocator {
  /**
   * Returns the first range whose text is exactly `searchText`, or null when
   * Word finds none or rejects the text as invalid or too long for a search.
   */
  async locate({
    context,
    container,
    searchText,
  }: WordTextLocationRequest): Promise<WordTextLocationResult> {
    try {
      const results = container.search(searchText, { matchCase: true, matchWholeWord: false });
      results.load("items");
      await context.sync();
      return results.items[0] ?? null;
    } catch (error) {
      if (stringifyUnknownError(error).includes("SearchStringInvalidOrTooLong")) {
        return null;
      }

      throw error;
    }
  }
}
