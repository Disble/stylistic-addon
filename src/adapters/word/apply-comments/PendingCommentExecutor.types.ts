import type { PendingStylisticComment } from "../ApplySuggestionCommand.types";

/** Inserts the comments a batch deferred; never rejects. */
export type PendingCommentInserter = {
  /** Inserts every pending comment, batched first and per item on failure. */
  insertAll: (comments: PendingStylisticComment[]) => Promise<void>;
};
