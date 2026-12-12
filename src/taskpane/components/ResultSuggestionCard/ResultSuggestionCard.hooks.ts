import {
  CARD_STATE_CLASS_SLOTS,
  STATUS_ICON_CLASS_SLOTS,
  STRIPE_CLASS_SLOTS,
} from "./ResultSuggestionCard.constants";
import {
  getCategoryAccent,
  getSeverityLabel,
  isCommentOnlyCard,
  resolveCategoryClass,
  resolveCardVisualState,
  resolveSeverityDotClass,
  resolveStateClass,
  shouldShowSeverity,
  shouldShowSuggestionDiff,
} from "./ResultSuggestionCard.helpers";
import { useResultSuggestionCardStyles } from "./ResultSuggestionCard.styles";
import type {
  ResultSuggestionCardClasses,
  ResultSuggestionCardViewModel,
} from "./ResultSuggestionCard.types";
import type { ResultsPanelCardState } from "../../ResultsPanelStore";

/** Resolves the Fluent classes and derived view-model for one suggestion card. */
export function useResultSuggestionCard(
  card: ResultsPanelCardState
): ResultSuggestionCardViewModel {
  const styles = useResultSuggestionCardStyles();
  const isCommentOnly = isCommentOnlyCard(card);
  const cardVisualState = resolveCardVisualState(card);
  const categoryAccent = getCategoryAccent(card.suggestion.category);

  const classes: ResultSuggestionCardClasses = {
    root: styles.root,
    card: `${styles.card} ${resolveStateClass(styles, cardVisualState, CARD_STATE_CLASS_SLOTS)}`.trim(),
    stateStripe:
      `${styles.stripeBase} ${resolveStateClass(styles, cardVisualState, STRIPE_CLASS_SLOTS)}`.trim(),
    badgeRow: styles.badgeRow,
    categoryPill:
      `${styles.categoryPillBase} ${resolveCategoryClass(styles, categoryAccent)}`.trim(),
    severityIndicator: styles.severityIndicator,
    severityDot:
      `${styles.severityDotBase} ${resolveSeverityDotClass(styles, card.suggestion.severity)}`.trim(),
    severityLabel: styles.severityLabel,
    statusIcon:
      `${styles.statusIconBase} ${resolveStateClass(styles, cardVisualState, STATUS_ICON_CLASS_SLOTS)}`.trim(),
    diff: styles.diff,
    original: styles.original,
    suggested: styles.suggested,
    justification: styles.justification,
    clickableArea: styles.clickableArea,
    failureLabel: styles.failureLabel,
    failureDetail: styles.failureDetail,
    note: styles.note,
    footer: styles.footer,
    actions: styles.actions,
    feedbackTextarea: styles.feedbackTextarea,
  };

  return {
    classes,
    isCommentOnly,
    showDiff: shouldShowSuggestionDiff(card),
    showSeverity: shouldShowSeverity(card),
    cardVisualState,
    categoryAccent,
    severityLabel: getSeverityLabel(card.suggestion.severity),
    acceptLabel: isCommentOnly ? "Entendido" : "Aceptar",
    rejectLabel: isCommentOnly ? "Ignorar" : "Rechazar",
    acceptAriaLabel: isCommentOnly ? "Marcar comentario como entendido" : "Aceptar sugerencia",
    rejectAriaLabel: isCommentOnly ? "Ignorar comentario" : "Rechazar sugerencia",
    feedbackToggleAriaLabel: card.feedbackOpen ? "Cerrar feedback" : "Dejar feedback",
  };
}
