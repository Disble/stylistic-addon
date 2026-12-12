import type { SuggestionActionResult } from "../../domain/suggestion/SuggestionResolutionWorkflow";
import type {
  AppliedSuggestionProgressState,
  SuggestionProgressSummaryModel,
} from "./SuggestionProgressSummary.types";

/** Builds the primary copy focused on how much review work remains. */
export function buildHumanPlanningSummary(
  scopePrefix: string,
  applied: number,
  resolved: number,
  remaining: number
): string {
  if (applied === 0) {
    return `${scopePrefix}No hay sugerencias aplicadas para revisar.`;
  }

  if (remaining === 0) {
    if (resolved === 0) {
      return `${scopePrefix}Ya no te quedan sugerencias aplicadas por revisar.`;
    }

    return `${scopePrefix}Ya no te quedan sugerencias aplicadas por revisar. ${resolved} ${pluralize(
      resolved,
      "ya resuelta.",
      "ya resueltas."
    )}`;
  }

  const suggestionLabel = pluralize(applied, "sugerencia aplicada", "sugerencias aplicadas");
  const resolvedText =
    resolved === 0
      ? "Todavía no resolviste ninguna."
      : `${resolved} ${pluralize(resolved, "ya resuelta.", "ya resueltas.")}`;

  return `${scopePrefix}Te faltan ${remaining} de ${applied} ${suggestionLabel} por revisar. ${resolvedText}`;
}

/** Counts how many applied suggestions currently belong to one progress bucket. */
export function countAppliedState(
  model: SuggestionProgressSummaryModel,
  state: AppliedSuggestionProgressState
): number {
  let count = 0;
  for (const currentState of model.appliedStates.values()) {
    if (currentState === state) {
      count += 1;
    }
  }

  return count;
}

/** Returns the singular or plural copy for a count. */
function pluralize(count: number, singular: string, plural: string): string {
  return count === 1 ? singular : plural;
}

/** Maps a document resolution outcome to a live summary bucket. */
export function mapActionStatusToProgressState(
  status: SuggestionActionResult["status"]
): AppliedSuggestionProgressState | null {
  switch (status) {
    case "accepted":
    case "rejected":
      return "resolved";
    case "identity-lost":
    case "ambiguous-location":
    case "mixed-group":
    case "cc-not-found":
      return "needs-attention";
    case "unobservable":
    case "not-found":
    case "error":
      return "pending";
  }
}
