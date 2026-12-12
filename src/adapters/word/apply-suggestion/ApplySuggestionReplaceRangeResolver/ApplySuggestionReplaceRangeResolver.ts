/* global Word, console */

import type { Suggestion } from "../../../../domain/suggestion/Suggestion.types";
import { applySuggestionObservability } from "../../../observability/ConsoleApplySuggestionObservabilityAdapter";
import type { ApplySuggestionRangeCandidateDiagnostics } from "../../../observability/ConsoleApplySuggestionObservabilityAdapter";
import type { ApplySuggestionReviewedText } from "./ApplySuggestionReplaceRangeResolver.types";

/**
 * Verifies the inserted/current side of a replace before it is annotated.
 */
export class ApplySuggestionReplaceRangeResolver {
  constructor(
    private readonly suggestion: Suggestion,
    private readonly commandId: string
  ) {}

  /** Reads current/original reviewed text for one Word range. */
  private async readReviewedText(
    context: Word.RequestContext,
    range: Word.Range
  ): Promise<ApplySuggestionReviewedText> {
    const current = range.getReviewedText("Current");
    const original = range.getReviewedText("Original");
    await context.sync();

    return {
      current: current.value,
      original: original.value,
    };
  }

  /** Reads and logs the shape Word exposes for the range the replace returned. */
  private async inspectMutationRange(
    context: Word.RequestContext,
    mutationRange: Word.Range,
    expectedCurrentText: string
  ): Promise<ApplySuggestionRangeCandidateDiagnostics> {
    mutationRange.load("text");
    const reviewedText = await this.readReviewedText(context, mutationRange);
    await context.sync();

    const diagnostics = {
      text: mutationRange.text,
      current: reviewedText.current,
      original: reviewedText.original,
      passes: reviewedText.current === expectedCurrentText && reviewedText.original.length === 0,
    };

    applySuggestionObservability.logResolverCandidate(this.commandId, "mutationRange", diagnostics);

    return diagnostics;
  }

  /**
   * Returns the range to annotate for a replace: the range Word returned for
   * the inserted text, when it holds exactly that text and nothing of the
   * original side. Otherwise there is nothing safe to annotate.
   *
   * Office.js only guarantees that `insertText(..., replace)` returns a `Range`;
   * it does NOT guarantee that the range is isolated to the inserted side while
   * Track Changes is on, so the range is verified before it is used.
   */
  async resolveReplaceAnnotationRange(
    context: Word.RequestContext,
    mutationRange: Word.Range
  ): Promise<Word.Range | null> {
    const diagnostics = await this.inspectMutationRange(
      context,
      mutationRange,
      this.suggestion.suggestedText ?? ""
    );

    if (diagnostics.passes) {
      return mutationRange;
    }

    console.warn(
      `⚠️ [ApplySuggestionCommand] "${this.commandId}": no se pudo aislar el rango insertado actual (current="${diagnostics.current}", original="${diagnostics.original}")`
    );

    return null;
  }
}
