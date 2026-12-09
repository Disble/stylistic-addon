import type { CommandResult } from "../../domain/DocumentApplication.types";

/** Batch-provided options for applying one suggestion. */
export type ApplySuggestionCommandOptions = {
  /**
   * The suggestion's context as Word exposes it after an earlier change of the
   * same batch. Searched only after the suggestion's own context misses.
   */
  rebasedContext?: string;
};

/** A Stylistic comment whose insertion the batch defers until every suggestion is mutated. */
export type PendingStylisticComment = {
  /** Id of the suggestion the comment belongs to. */
  suggestionId: string;
  /** Tag of the content control whose range the comment annotates. */
  tag: string;
  /** Comment text (`[Category]\njustification`). */
  content: string;
};

/** Outcome of applying one suggestion, plus the comment still to insert on success. */
export type ApplySuggestionCommandResult = CommandResult & {
  pendingComment?: PendingStylisticComment;
};
