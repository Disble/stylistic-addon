import type { PendingSuggestionComment } from "../../../../domain/DocumentApplication.types";

/** Inserts the comments a batch deferred; never rejects. */
export type PendingCommentInserter = {
  /** Inserts every pending comment in one sync; never retried. */
  insertAll: (comments: readonly PendingSuggestionComment[]) => Promise<void>;
};
