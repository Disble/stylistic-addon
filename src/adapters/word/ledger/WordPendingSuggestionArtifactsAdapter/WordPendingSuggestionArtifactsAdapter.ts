/* global Word */

import type { IPendingArtifactsPort } from "../../../../domain/ports";
import { STYLISTIC_OPERATIONAL_WRAPPER_TAG_PREFIX } from "../../../../infrastructure/config";
import { COMMENT_ONLY_TAG_PREFIX } from "./WordPendingSuggestionArtifactsAdapter.constants";

/**
 * Reads which suggestions can still be resolved by Stylistic: those whose
 * operational wrapper (track-change) or comment-only content control is still
 * in the document. Comments are ignored on purpose: Word deletes a comment by
 * itself when the resolution removes the text it is anchored to.
 */
export class WordPendingSuggestionArtifactsAdapter implements IPendingArtifactsPort {
  async getPendingSuggestionIds(): Promise<ReadonlySet<string>> {
    return Word.run(async (context) => {
      const contentControls = context.document.contentControls;
      contentControls.load("items/tag");
      await context.sync();
      const ids = new Set<string>();
      for (const { tag } of contentControls.items) {
        const value = tag ?? "";
        if (value.startsWith(STYLISTIC_OPERATIONAL_WRAPPER_TAG_PREFIX)) {
          ids.add(value.slice(STYLISTIC_OPERATIONAL_WRAPPER_TAG_PREFIX.length));
        } else if (value.startsWith(COMMENT_ONLY_TAG_PREFIX)) {
          ids.add(value.slice(COMMENT_ONLY_TAG_PREFIX.length));
        }
      }
      return ids;
    });
  }
}
