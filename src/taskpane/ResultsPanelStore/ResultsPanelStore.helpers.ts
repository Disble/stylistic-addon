import type { SuggestionApplicationFailure } from "../../domain/DocumentApplication.types";
import type { LedgerEntry } from "../../domain/review/ReviewLedger";
import type {
  Suggestion,
  SuggestionNavigationResult,
  SuggestionState,
} from "../../domain/suggestion/Suggestion.types";
import { mapResultStatusToState } from "../../domain/suggestion/SuggestionStateMachine";
import type {
  SuggestionActionResult,
  SuggestionResolutionMediatorResult,
} from "../../domain/suggestion/SuggestionResolutionWorkflow";
import { enqueueWordTask } from "../ResolutionQueueStore";
import {
  applySuggestionProgressOutcome,
  buildSuggestionProgressSummaryText,
} from "../SuggestionProgressSummary";
import {
  setTaskpaneCleanupVisible,
  setTaskpaneDisableTrackChangesCtaVisible,
  showTaskpaneStatus,
} from "../TaskpaneShellStore";
import {
  RESOLVED_OUTSIDE_STYLISTIC_NOTE,
  RESULTS_PANEL_SESSION,
  useResultsPanelStore,
} from "./ResultsPanelStore.constants";
import type { SuggestionProgressSummaryModel } from "../SuggestionProgressSummary";
import type {
  ResolutionOrigin,
  ResultsCardGroup,
  ResultsPanelCardState,
  ResultsPanelContext,
} from "./ResultsPanelStore.types";

/** Builds the cards of a fresh analysis: failed applies are inert, the rest await the author. */
export function createInitialCards(
  suggestions: Suggestion[],
  failedSuggestions: SuggestionApplicationFailure[]
): ResultsPanelCardState[] {
  return suggestions.map((suggestion) => {
    const failure = failedSuggestions.find((entry) => entry.suggestion.id === suggestion.id);
    return createCard(suggestion, failure);
  });
}

/**
 * Builds cards from review-ledger entries, giving each the card the store would
 * hold had the author seen the same history in one session.
 */
export function createCardsFromLedger(entries: readonly LedgerEntry[]): ResultsPanelCardState[] {
  return entries.map((entry) => {
    const suggestion: Suggestion = entry.suggestion;
    const { review } = entry;

    switch (review.kind) {
      case "pending":
      case "resolution-requested":
        return createCard(suggestion, undefined);
      case "apply-failed":
        return createCard(suggestion, {
          suggestion,
          reason: review.reason,
          message: review.message,
          ...(review.stage ? { locateFailure: { stage: review.stage } } : {}),
        });
      case "resolved":
        return createProcessedCard(
          suggestion,
          review.action === "accept" ? "accepted" : "rejected",
          undefined
        );
      case "closed":
        return review.status === "resolved-outside-stylistic"
          ? createProcessedCard(suggestion, "unobservable", RESOLVED_OUTSIDE_STYLISTIC_NOTE)
          : createProcessedCard(
              suggestion,
              mapResultStatusToState(review.status),
              getResolutionNote(mapResultStatusToState(review.status), review.status)
            );
    }
  });
}

/** Orders cards by lifecycle group, keeping each group's relative order. */
export function sortCards(cards: readonly ResultsPanelCardState[]): ResultsPanelCardState[] {
  const groups: Record<ResultsCardGroup, ResultsPanelCardState[]> = {
    active: [],
    processed: [],
    failed: [],
  };

  for (const card of cards) {
    groups[card.cardGroup].push(card);
  }

  return [...groups.active, ...groups.processed, ...groups.failed];
}

/** The note a card shows after a resolution outcome, if the outcome needs one. */
function getResolutionNote(
  nextState: SuggestionState,
  status: SuggestionActionResult["status"]
): string | undefined {
  switch (nextState) {
    case "identity-lost":
      return "(metadata inconsistente; reanalizá la sugerencia)";
    case "ambiguous-location":
    case "mixed-group":
      return "(resolución ambigua; reanalizá la sugerencia)";
    case "unobservable":
      return "(Word no confirmó la resolución; reintentá)";
    case "error":
      if (status === "cc-not-found") {
        return "(aplicación falló)";
      }
      return "(no se pudo resolver; reintentá)";
    default:
      return undefined;
  }
}

/** Builds one card for a suggestion; a failure makes it an inert not-applied card. */
function createCard(
  suggestion: Suggestion,
  failure: SuggestionApplicationFailure | undefined
): ResultsPanelCardState {
  const isNotFoundFailure = failure?.reason === "not-found";

  return {
    cardGroup: failure ? "failed" : "active",
    feedbackComment: "",
    feedbackOpen: false,
    failure,
    hideActions: Boolean(failure),
    isFailed: Boolean(failure),
    isNotFoundFailure,
    isResolving: false,
    state: "pending",
    suggestion,
  };
}

/** Builds a card already settled in the processed group, with the note its history implies. */
function createProcessedCard(
  suggestion: Suggestion,
  state: SuggestionState,
  resolutionNote: string | undefined
): ResultsPanelCardState {
  return {
    ...createCard(suggestion, undefined),
    cardGroup: "processed",
    hideActions: true,
    resolutionNote,
    state,
  };
}

/** The toast text announcing how many not-applied cards the author discarded. */
export function buildDiscardToastMessage(count: number): string {
  return count === 1 ? "1 sugerencia descartada" : `${count} sugerencias descartadas`;
}

/** Puts discarded cards back at the positions they held before the discard. */
export function restoreDiscardedCards(
  current: readonly ResultsPanelCardState[],
  discarded: readonly ResultsPanelCardState[],
  orderBefore: readonly string[]
): ResultsPanelCardState[] {
  const byId = new Map([...current, ...discarded].map((card) => [card.suggestion.id, card]));
  const ordered = orderBefore.flatMap((id) => byId.get(id) ?? []);
  const known = new Set(orderBefore);
  return [...ordered, ...current.filter((card) => !known.has(card.suggestion.id))];
}

/** Moves the summary's not-applied counts by `delta` per card (-1 on discard, +1 on undo). */
export function shiftFailedCounts(
  model: SuggestionProgressSummaryModel,
  cards: readonly ResultsPanelCardState[],
  delta: 1 | -1
): void {
  for (const card of cards) {
    if (card.isNotFoundFailure) {
      model.notFound += delta;
    } else {
      model.failedOther += delta;
    }
  }
}

/**
 * Puts a card that Word did not confirm back where it was: before the nearest
 * card that followed it at click time and is still in that group. Followers
 * clicked after it may have left the group meanwhile.
 */
function returnToOrigin(
  cards: readonly ResultsPanelCardState[],
  cardId: string,
  origin: ResolutionOrigin
): ResultsPanelCardState[] {
  const moving = cards.find((entry) => entry.suggestion.id === cardId);
  if (!moving) {
    return [...cards];
  }
  const rest = cards.filter((entry) => entry.suggestion.id !== cardId);
  const followerIndex = findNearestFollowerIndex(rest, origin);
  if (followerIndex < 0) {
    return [...rest, moving];
  }
  return [...rest.slice(0, followerIndex), moving, ...rest.slice(followerIndex)];
}

/** Finds where a card returns to: the position of the nearest follower still in the list. */
function findNearestFollowerIndex(
  cards: readonly ResultsPanelCardState[],
  origin: ResolutionOrigin
): number {
  const indexById = new Map<string, number>();
  cards.forEach((entry, index) => {
    if (entry.cardGroup === origin.previousGroup) {
      indexById.set(entry.suggestion.id, index);
    }
  });
  for (const followerId of origin.followerIds) {
    const index = indexById.get(followerId);
    if (index !== undefined) {
      return index;
    }
  }
  return -1;
}

/** Cancels the pending auto-dismiss of the toast on screen. */
export function clearToastTimer(): void {
  if (RESULTS_PANEL_SESSION.toastTimer !== undefined) {
    clearTimeout(RESULTS_PANEL_SESSION.toastTimer);
    RESULTS_PANEL_SESSION.toastTimer = undefined;
  }
}

/** Cancels the pending fold or removal of the summary strip on screen. */
export function clearStripTimer(): void {
  if (RESULTS_PANEL_SESSION.stripTimer !== undefined) {
    clearTimeout(RESULTS_PANEL_SESSION.stripTimer);
    RESULTS_PANEL_SESSION.stripTimer = undefined;
  }
}

/** Finds one card of the panel by suggestion id. */
export function findResultsPanelCard(cardId: string): ResultsPanelCardState | undefined {
  return useResultsPanelStore.getState().cards.find((card) => card.suggestion.id === cardId);
}

/** Note shown on a card when Word could not navigate to its suggestion safely. */
export function getNavigationNote(result: SuggestionNavigationResult): string | undefined {
  if (result.status === "navigated") {
    return undefined;
  }

  return "(no se pudo ubicar la sugerencia de forma segura)";
}

/**
 * Optimistic resolution: the card moves at once to the processed group in a
 * "confirming" state, and the mediator call runs in a serial background queue.
 * The card only reaches its final state, and the summary, CTAs and feedback
 * only change, after Word certifies the resolution; otherwise the card returns
 * to its previous group with its actions and a note.
 */
export function resolveResultsPanelSuggestion(
  cardId: string,
  action: "accept" | "reject"
): Promise<void> {
  const deps = RESULTS_PANEL_SESSION.context.deps;
  const card = findResultsPanelCard(cardId);
  if (!deps || !card || card.isFailed || card.isResolving || card.hideActions) {
    return Promise.resolve();
  }

  const previousGroup = card.cardGroup;
  const feedbackComment = getFeedbackComment(cardId);
  const cardsAtClick = useResultsPanelStore.getState().cards;
  const followerIds = cardsAtClick
    .slice(cardsAtClick.indexOf(card) + 1)
    .map((entry) => entry.suggestion.id);

  updateResultsPanelCards((cards) =>
    cards.map((entry) =>
      entry.suggestion.id === cardId
        ? {
            ...entry,
            cardGroup: "processed",
            hideActions: true,
            isResolving: true,
            navigationNote: undefined,
            resolutionNote: undefined,
          }
        : entry
    )
  );

  const panel = RESULTS_PANEL_SESSION.context;
  return enqueueWordTask(() =>
    certifyResolution(deps, card, action, feedbackComment, { panel, previousGroup, followerIds })
  );
}

/** Runs one accept or reject through the mediator and settles the card with Word's certified outcome. */
async function certifyResolution(
  deps: NonNullable<ResultsPanelContext["deps"]>,
  card: ResultsPanelCardState,
  action: "accept" | "reject",
  feedbackComment: string | undefined,
  origin: ResolutionOrigin
): Promise<void> {
  const { previousGroup } = origin;
  // The panel was replaced while this job waited or ran (a new analysis or a
  // restore): its cards and counts come from a fresh read, so leave them alone.
  const isStale = (): boolean => RESULTS_PANEL_SESSION.context !== origin.panel;
  const cardId = card.suggestion.id;
  if (isStale()) {
    // The card the author clicked no longer exists, so Word must not act on it.
    return;
  }
  let result: SuggestionResolutionMediatorResult;

  try {
    result =
      action === "accept"
        ? await deps.acceptSuggestion(card.suggestion, feedbackComment)
        : await deps.rejectSuggestion(card.suggestion, feedbackComment);
  } catch (error) {
    if (isStale()) {
      return;
    }
    const message = error instanceof Error ? error.message : String(error);

    showTaskpaneStatus(message || "Error desconocido al resolver sugerencia", "error");
    updateResultsPanelCards((cards) =>
      returnToOrigin(cards, cardId, origin).map((entry) =>
        entry.suggestion.id === cardId
          ? {
              ...entry,
              cardGroup: previousGroup,
              hideActions: false,
              isResolving: false,
              resolutionNote: getResolutionNote("error", "error"),
              state: "error",
            }
          : entry
      )
    );
    return;
  }

  if (isStale()) {
    return;
  }

  const nextState = mapResultStatusToState(result.status);

  if (RESULTS_PANEL_SESSION.context.summaryModel) {
    applySuggestionProgressOutcome(
      RESULTS_PANEL_SESSION.context.summaryModel,
      cardId,
      result.status
    );
  }

  setTaskpaneDisableTrackChangesCtaVisible(result.taskpaneState.showDisableTrackChangesCta);
  setTaskpaneCleanupVisible(result.taskpaneState.showCleanupSection);
  showResolutionStatus(nextState, result);

  const isTerminalProcessed =
    nextState === "accepted" ||
    nextState === "rejected" ||
    nextState === "identity-lost" ||
    nextState === "ambiguous-location" ||
    nextState === "mixed-group" ||
    result.status === "cc-not-found";

  updateResultsPanelCards((cards) =>
    (isTerminalProcessed ? cards : returnToOrigin(cards, cardId, origin)).map((entry) =>
      entry.suggestion.id === cardId
        ? {
            ...entry,
            cardGroup: isTerminalProcessed ? "processed" : previousGroup,
            hideActions: isTerminalProcessed,
            isResolving: false,
            resolutionNote: getResolutionNote(nextState, result.status),
            state: nextState,
          }
        : entry
    )
  );
}

/** Shows the status message that a resolution outcome calls for, if any. */
function showResolutionStatus(
  nextState: ResultsPanelCardState["state"],
  result: SuggestionResolutionMediatorResult
): void {
  if (
    nextState === "identity-lost" ||
    nextState === "ambiguous-location" ||
    nextState === "mixed-group"
  ) {
    showTaskpaneStatus(
      result.error ?? "La identidad persistida de la sugerencia no permite resolver con seguridad.",
      "error"
    );
  }

  if (nextState === "unobservable") {
    showTaskpaneStatus(
      result.error ?? "No se pudo confirmar el estado de la sugerencia en Word. Reintentá.",
      "error"
    );
  }

  if (nextState === "error" && result.status !== "cc-not-found") {
    showTaskpaneStatus(result.error ?? "Error desconocido al resolver sugerencia", "error");
  }
}

/** Reads the trimmed feedback comment of a card, or undefined when it is empty. */
function getFeedbackComment(cardId: string): string | undefined {
  const feedbackComment = findResultsPanelCard(cardId)?.feedbackComment.trim();
  return feedbackComment && feedbackComment.length > 0 ? feedbackComment : undefined;
}

/** Applies a card update to the store and recomputes the summary text from the live model. */
export function updateResultsPanelCards(
  updater: (cards: readonly ResultsPanelCardState[]) => ResultsPanelCardState[]
): void {
  useResultsPanelStore.setState((state) => {
    const cards = updater(state.cards);
    const summaryText = RESULTS_PANEL_SESSION.context.summaryModel
      ? buildSuggestionProgressSummaryText(
          RESULTS_PANEL_SESSION.context.summaryModel,
          RESULTS_PANEL_SESSION.context.isSelection
        )
      : state.summaryText;

    return {
      cards: sortCards(cards),
      summaryText,
    };
  });
}
