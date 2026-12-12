/**
 * SuggestionProgressSummary — taskpane-only progress accounting for the live
 * results summary shown above the suggestion list.
 *
 * This module intentionally stays in the presentation layer: it translates the
 * already-known apply outcome plus later user resolution outcomes into a
 * user-facing summary sentence.
 *
 * @module SuggestionProgressSummary
 */

import type { ApplySuggestionsResult } from "../../domain/DocumentApplication.types";
import type { LedgerEntry } from "../../domain/review/ReviewLedger";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";
import type { SuggestionActionResult } from "../../domain/suggestion/SuggestionResolutionWorkflow";
import type {
  AppliedSuggestionProgressState,
  SuggestionProgressSummaryModel,
} from "./SuggestionProgressSummary.types";
import {
  buildHumanPlanningSummary,
  countAppliedState,
  mapActionStatusToProgressState,
} from "./SuggestionProgressSummary.helpers";

/**
 * Creates the initial live summary model from the pipeline completion payload.
 */
export function createSuggestionProgressSummaryModel(
  suggestions: Suggestion[],
  result: ApplySuggestionsResult,
  chunkErrors: string[]
): SuggestionProgressSummaryModel {
  const failedSuggestionIds = new Set<string>();
  for (const failure of result.failedSuggestions) {
    failedSuggestionIds.add(failure.suggestion.id);
  }

  const appliedStates = new Map<string, AppliedSuggestionProgressState>();
  for (const suggestion of suggestions) {
    if (!failedSuggestionIds.has(suggestion.id)) {
      appliedStates.set(suggestion.id, "pending");
    }
  }

  return {
    total: suggestions.length,
    applied: result.successCount,
    notFound: result.failedSuggestions.filter((failure) => failure.reason === "not-found").length,
    failedOther: result.failedSuggestions.filter((failure) => failure.reason !== "not-found")
      .length,
    chunkErrors: chunkErrors.length,
    appliedStates,
  };
}

/**
 * Creates the live summary model from review-ledger entries, so a panel rebuilt
 * from the document's memory counts exactly like one built from an analysis.
 *
 * A suggestion resolved outside Stylistic counts as resolved: the author is
 * done with it. Other closed outcomes need attention, as after a live resolution.
 */
export function createSuggestionProgressSummaryModelFromLedger(
  entries: readonly LedgerEntry[],
  chunkErrors: readonly string[]
): SuggestionProgressSummaryModel {
  const appliedStates = new Map<string, AppliedSuggestionProgressState>();
  let notFound = 0;
  let failedOther = 0;

  for (const { suggestion, review } of entries) {
    switch (review.kind) {
      case "apply-failed":
        if (review.reason === "not-found") {
          notFound += 1;
        } else {
          failedOther += 1;
        }
        break;
      case "resolved":
        appliedStates.set(suggestion.id, "resolved");
        break;
      case "closed":
        appliedStates.set(
          suggestion.id,
          review.status === "resolved-outside-stylistic" ? "resolved" : "needs-attention"
        );
        break;
      case "pending":
      case "resolution-requested":
        appliedStates.set(suggestion.id, "pending");
        break;
    }
  }

  return {
    total: entries.length,
    applied: appliedStates.size,
    notFound,
    failedOther,
    chunkErrors: chunkErrors.length,
    appliedStates,
  };
}

/**
 * Applies a resolution outcome to the live summary model.
 *
 * Retryable outcomes keep the suggestion in `pending`. Terminal warning states
 * such as `identity-lost` and `cc-not-found` move it to `needs-attention` so
 * the user can distinguish true progress from blocked work.
 */
export function applySuggestionProgressOutcome(
  model: SuggestionProgressSummaryModel,
  suggestionId: string,
  status: SuggestionActionResult["status"]
): void {
  if (!model.appliedStates.has(suggestionId)) {
    return;
  }

  const nextState = mapActionStatusToProgressState(status);
  if (!nextState) {
    return;
  }

  model.appliedStates.set(suggestionId, nextState);
}

/** Builds the user-facing summary sentence from the current live model. */
export function buildSuggestionProgressSummaryText(
  model: SuggestionProgressSummaryModel,
  isSelection: boolean
): string {
  const scopePrefix = isSelection ? "Sobre selección — " : "";
  const resolved = countAppliedState(model, "resolved");
  const remaining = countAppliedState(model, "pending");
  const needsAttention = countAppliedState(model, "needs-attention");

  let summaryText = buildHumanPlanningSummary(scopePrefix, model.applied, resolved, remaining);

  if (model.notFound > 0) {
    summaryText += ` ${model.notFound} no encontrada(s) en el texto.`;
  }
  if (model.failedOther > 0) {
    summaryText += ` ${model.failedOther} no pudo/pudieron aplicarse.`;
  }
  if (needsAttention > 0) {
    summaryText += ` ${needsAttention} requiere(n) revisión manual.`;
  }
  if (model.chunkErrors > 0) {
    summaryText += ` ${model.chunkErrors} fragmento(s) con error.`;
  }

  return summaryText;
}
