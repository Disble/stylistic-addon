/**
 * WordTextLocatorAdapter — bridges pure text-search heuristics to Office.js
 * search execution.
 *
 * This adapter owns the operational details of locating text ranges in a Word
 * container (`Word.Body` or `Word.Range`) while delegating normalization and
 * candidate derivation to `TextSearchCore`.
 *
 * @module WordTextLocatorAdapter
 */

import { DEFAULT_WORD_SEARCH_MAX_LENGTH } from "../../core/text-search/TextSearchCore.constants";
import {
  findUniqueLocatorSubstring,
  findWhitespaceInsensitiveSlice,
} from "../../core/text-search/TextSearchCore";
import { stringifyUnknownError } from "./WordTextLocatorAdapter.helpers";
import type {
  TextLocator,
  WordSearchContainer,
  WordTextLocationRequest,
} from "./WordTextLocatorContext.types";
import type { WordTextLocationResult } from "./WordTextLocatorAdapter.types";

/** Locates Word ranges using text-search heuristics plus Office.js search. */
export class WordTextLocatorAdapter implements TextLocator {
  /** Detects Word search rejections caused by invalid or too-long strings. */
  private static isSearchInvalidError(error: unknown): boolean {
    return stringifyUnknownError(error).includes("SearchStringInvalidOrTooLong");
  }

  /** Runs one Word search attempt and normalizes invalid-search failures. */
  private async runSearchAttempt(
    requestContext: Word.RequestContext,
    container: WordSearchContainer,
    searchText: string,
    options: Record<string, boolean>
  ): Promise<{ invalid: boolean; results?: Word.RangeCollection }> {
    try {
      const results = container.search(searchText, options);
      results.load("items");
      await requestContext.sync();
      return { invalid: false, results };
    } catch (error) {
      if (WordTextLocatorAdapter.isSearchInvalidError(error)) {
        return { invalid: true };
      }

      throw error;
    }
  }

  /**
   * Finds the text in the container's own text ignoring whitespace, then asks
   * Word for a locator of that slice that is unique in the container.
   */
  private async resolveByWhitespaceScan(
    requestContext: Word.RequestContext,
    container: WordSearchContainer,
    searchText: string,
    searchOptions: Record<string, boolean>
  ): Promise<WordTextLocationResult> {
    container.load("text");
    await requestContext.sync();

    const rawSlice = findWhitespaceInsensitiveSlice(searchText, container.text);
    if (!rawSlice) {
      return null;
    }

    const fallbackSearchText = findUniqueLocatorSubstring(rawSlice, container.text);
    if (!fallbackSearchText) {
      return null;
    }

    const fallbackAttempt = await this.runSearchAttempt(
      requestContext,
      container,
      fallbackSearchText,
      searchOptions
    );
    return fallbackAttempt.results?.items[0] ?? null;
  }

  /**
   * Locates text inside a Word search container: Word's exact search first,
   * then the scan of the container's own text. Text longer than Word's limit
   * goes straight to the scan.
   */
  async locate({
    context,
    container,
    searchText,
  }: WordTextLocationRequest): Promise<WordTextLocationResult> {
    const searchOptions = { matchCase: true, matchWholeWord: false };

    if (searchText.length <= DEFAULT_WORD_SEARCH_MAX_LENGTH) {
      const exactAttempt = await this.runSearchAttempt(
        context,
        container,
        searchText,
        searchOptions
      );
      const exactRange = exactAttempt.results?.items[0];
      if (exactRange) {
        return exactRange;
      }
    }

    return this.resolveByWhitespaceScan(context, container, searchText, searchOptions);
  }
}
