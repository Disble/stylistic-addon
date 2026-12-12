import type { SuggestionApplicationFailureReason } from "../../../domain/DocumentApplication.types";
import type { CardStateClassSlots, CardVisualState } from "./ResultSuggestionCard.types";

/** Accessible label used for each rendered card status icon. */
export const STATUS_ICON_LABEL: Record<CardVisualState, string | null> = {
  pending: null,
  accepted: "Sugerencia aceptada",
  rejected: "Sugerencia rechazada",
  failed: "Sugerencia fallida",
  "not-found": "Sugerencia no encontrada en el documento",
};

/** Humanized severity label used by the inline severity indicator. */
export const RESULT_SUGGESTION_CARD_SEVERITY_LABEL = {
  high: "alta",
  medium: "media",
  low: "baja",
} as const;

/** Regex used to normalize accents before resolving category slugs. */
export const RESULT_SUGGESTION_CARD_DIACRITIC_PATTERN = /[̀-ͯ]/g;

/** What the card tells the user for each failure reason the addressing step reports. */
export const FAILURE_REASON_TEXT: Partial<Record<SuggestionApplicationFailureReason, string>> = {
  "paragraph-changed": "El párrafo cambió. Vuelve a analizarlo.",
  conflict: "En conflicto con otra sugerencia del mismo texto.",
  ambiguous: "El texto aparece varias veces en el párrafo.",
  "unsupported-paragraph-edit": "Los cambios entre párrafos aún no se pueden aplicar.",
};

/** Style slot that tints the outer card for each visual state. */
export const CARD_STATE_CLASS_SLOTS: CardStateClassSlots = {
  pending: "cardStatePending",
  accepted: "cardStateAccepted",
  rejected: "cardStateRejected",
  failed: "cardStateFailed",
  "not-found": "cardStateNotFound",
};

/** Style slot that colors the left stripe for each visual state. */
export const STRIPE_CLASS_SLOTS: CardStateClassSlots = {
  pending: "stripePending",
  accepted: "stripeAccepted",
  rejected: "stripeRejected",
  failed: "stripeFailed",
  "not-found": "stripeNotFound",
};

/** Style slot that colors the status icon for each visual state; pending shows no icon. */
export const STATUS_ICON_CLASS_SLOTS: CardStateClassSlots = {
  pending: null,
  accepted: "statusIconAccepted",
  rejected: "statusIconRejected",
  failed: "statusIconFailed",
  "not-found": "statusIconNotFound",
};
