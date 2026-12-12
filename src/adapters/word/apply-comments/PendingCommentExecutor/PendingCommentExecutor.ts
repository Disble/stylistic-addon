/* global Word, console */

import type { PendingSuggestionComment } from "../../../../domain/DocumentApplication.types";
import type { PendingCommentInserter } from "./PendingCommentExecutor.types";

/**
 * Inserts the comments an apply batch deferred, in one `Word.run`, so Word
 * lays comments out once instead of once per suggestion.
 *
 * The content controls are resolved first (a cheap read, before any comment
 * exists); a missing one is logged and skipped. Then every comment is inserted
 * with a single sync. That sync is not retried: Office.js batches are not
 * transactional, so a retry could insert a comment Word already added. A
 * comment that is not inserted is logged; the suggestion stays applied and
 * the resolver tolerates a missing comment.
 */
export class PendingCommentExecutor implements PendingCommentInserter {
  async insertAll(comments: readonly PendingSuggestionComment[]): Promise<void> {
    if (comments.length === 0) {
      return;
    }

    try {
      await Word.run(async (context) => {
        const contentControls = context.document.contentControls;
        contentControls.load("items/tag");
        await context.sync();

        for (const comment of comments) {
          const control = contentControls.items.find((item) => item.tag === comment.tag);
          if (!control) {
            console.warn(
              `⚠️ [PendingCommentExecutor] "${comment.suggestionId}": content control not found, comment not inserted`
            );
            continue;
          }
          control.getRange().insertComment(comment.content);
        }
        await context.sync();
      });
    } catch (error) {
      console.warn(
        `⚠️ [PendingCommentExecutor] comment insertion failed for ${comments.length} suggestion(s); some comments may be missing: ${this.describe(error)}`
      );
    }
  }

  private describe(error: unknown): string {
    return error instanceof Error ? error.message : String(error);
  }
}
