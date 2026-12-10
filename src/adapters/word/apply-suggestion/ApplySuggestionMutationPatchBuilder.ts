import type { ApplyMutationPatch, ChangeType } from "../../../domain/DocumentApplication.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";

/**
 * Encapsulates change classification and the paragraph record of an apply.
 */
export class ApplySuggestionMutationPatchBuilder {
  /**
   * Determines the type of tracked change operation for a suggestion.
   *
   * Must only be called for `track-change` suggestions where `suggestedText`
   * belongs to the mutation branch. Comment-only suggestions are handled by the
   * command orchestrator and never reach this classifier.
   */
  classifyChange(suggestion: Suggestion): ChangeType {
    const hasOriginal = suggestion.anchor.length > 0;
    const hasSuggested = (suggestion.suggestedText?.length ?? 0) > 0;
    if (hasOriginal && !hasSuggested) return "delete";
    if (!hasOriginal && hasSuggested) return "insert";
    return "replace";
  }

  /** Records the paragraph of one successful replacement, before and after it. */
  buildApplyMutationPatch(containerText: string, observedText?: string): ApplyMutationPatch {
    return {
      originalText: containerText,
      ...(observedText !== undefined && observedText !== containerText ? { observedText } : {}),
    };
  }

  /** Converts unknown error values into a stable, readable log message. */
  stringifyUnknownError(error: unknown): string {
    if (error instanceof Error) {
      return error.message;
    }
    if (typeof error === "string") {
      return error;
    }
    try {
      return JSON.stringify(error);
    } catch {
      return Object.prototype.toString.call(error);
    }
  }
}
