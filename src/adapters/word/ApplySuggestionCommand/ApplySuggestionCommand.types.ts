import type {
  CommandResult,
  PendingSuggestionComment,
} from "../../../domain/DocumentApplication.types";

/** Outcome of applying one suggestion, plus the comment still to insert on success. */
export type ApplySuggestionCommandResult = CommandResult & {
  pendingComment?: PendingSuggestionComment;
};
