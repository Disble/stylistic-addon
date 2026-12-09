import type {
  CommandResult,
  PendingSuggestionComment,
} from "../../domain/DocumentApplication.types";

/** Batch-provided options for applying one suggestion. */
export type ApplySuggestionCommandOptions = {
  /**
   * The suggestion's context as Word exposes it after an earlier change of the
   * same batch. Searched only after the suggestion's own context misses.
   */
  rebasedContext?: string;
};

/** Outcome of applying one suggestion, plus the comment still to insert on success. */
export type ApplySuggestionCommandResult = CommandResult & {
  pendingComment?: PendingSuggestionComment;
};
