import type { SuggestionApplicationFailure } from "../../../domain/DocumentApplication.types";
import type { SuggestionSeverity } from "../../../domain/suggestion/Suggestion.types";
import type { ResultsPanelCardState } from "../../ResultsPanelStore";
import {
  FAILURE_REASON_TEXT,
  RESULT_SUGGESTION_CARD_DIACRITIC_PATTERN,
  RESULT_SUGGESTION_CARD_SEVERITY_LABEL,
} from "./ResultSuggestionCard.constants";
import type {
  CardVisualState,
  CardStateClassSlots,
  CategoryAccent,
  ResultSuggestionCardStyles,
} from "./ResultSuggestionCard.types";

/** Returns a humanized severity label for inline dot rendering. */
export function getSeverityLabel(severity: SuggestionSeverity): string {
  return RESULT_SUGGESTION_CARD_SEVERITY_LABEL[severity] ?? severity;
}

/** Resolves the visual state used to color the stripe and background tint. */
export function resolveCardVisualState(card: ResultsPanelCardState): CardVisualState {
  if (card.isNotFoundFailure) return "not-found";
  if (card.isFailed) return "failed";
  if (card.state === "accepted") return "accepted";
  if (card.state === "rejected") return "rejected";
  return "pending";
}

/** Maps the raw suggestion category to a stable accent slug (tolerant of accents). */
export function getCategoryAccent(category: string): CategoryAccent {
  const slug = category
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(RESULT_SUGGESTION_CARD_DIACRITIC_PATTERN, "");
  if (slug.startsWith("gramatic") || slug.startsWith("grammar")) return "grammar";
  if (slug.startsWith("ortograf") || slug.startsWith("spelling")) return "spelling";
  if (slug.startsWith("puntuac") || slug.startsWith("punctuation")) return "punctuation";
  if (slug.startsWith("estilo") || slug.startsWith("style")) return "style";
  return "neutral";
}

/** Returns the failure copy for a card that never applied successfully. */
export function getFailedSuggestionCopy(failure: SuggestionApplicationFailure): string {
  return failure.reason === "not-found"
    ? `No encontrado: "${failure.suggestion.anchor}"`
    : `No se pudo aplicar: "${failure.suggestion.anchor}"`;
}

/** Whether the card represents a comment-only suggestion (no diff). */
export function isCommentOnlyCard(card: ResultsPanelCardState): boolean {
  return card.suggestion.type === "comment-only";
}

/** Whether the card should render the original-vs-suggested diff block. */
export function shouldShowSuggestionDiff(card: ResultsPanelCardState): boolean {
  return card.suggestion.type !== "comment-only";
}

/** Whether the card should render the severity badge. */
export function shouldShowSeverity(card: ResultsPanelCardState): boolean {
  return card.isFailed !== true;
}

/**
 * Resolves the class for one card state from a state-to-slot table; a null slot
 * resolves to no class.
 */
export function resolveStateClass(
  styles: ResultSuggestionCardStyles,
  state: CardVisualState,
  slots: CardStateClassSlots
): string {
  const slot = slots[state];
  return slot === null ? "" : styles[slot];
}

/** Resolves the category pill class for one accent slug. */
export function resolveCategoryClass(
  styles: ResultSuggestionCardStyles,
  accent: CategoryAccent
): string {
  if (accent === "grammar") return styles.categoryGrammar;
  if (accent === "spelling") return styles.categorySpelling;
  if (accent === "punctuation") return styles.categoryPunctuation;
  if (accent === "style") return styles.categoryStyle;
  return styles.categoryNeutral;
}

/** Resolves the severity dot class for one severity level. */
export function resolveSeverityDotClass(
  styles: ResultSuggestionCardStyles,
  severity: SuggestionSeverity
): string {
  if (severity === "high") return styles.severityDotHigh;
  if (severity === "medium") return styles.severityDotMedium;
  return styles.severityDotLow;
}

/**
 * The detail line under a failed card: nothing for a real not-found (its label
 * already says it), the fixed text for a reason with one, else the message.
 */
export function getFailureDetail(failure: SuggestionApplicationFailure): string | null {
  if (failure.reason === "not-found") return null;
  return FAILURE_REASON_TEXT[failure.reason] ?? failure.message;
}

/** Expands one color into the four border-side colors Griffel needs, so a tone is declared once. */
export function toBorderColors(color: string): {
  borderTopColor: string;
  borderRightColor: string;
  borderBottomColor: string;
  borderLeftColor: string;
} {
  return {
    borderTopColor: color,
    borderRightColor: color,
    borderBottomColor: color,
    borderLeftColor: color,
  };
}
