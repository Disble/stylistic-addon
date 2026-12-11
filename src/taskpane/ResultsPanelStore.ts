import { create } from "zustand";
import type { ApplySuggestionsResult } from "../domain/DocumentApplication.types";
import type { LedgerEntry } from "../domain/review/ReviewLedger.types";
import { mapResultStatusToState } from "../domain/suggestion/SuggestionStateMachine";
import type { Suggestion, SuggestionNavigationResult } from "../domain/suggestion/Suggestion.types";
import type { SuggestionResolutionMediatorResult } from "../domain/suggestion/SuggestionResolutionWorkflow.types";
import {
  applySuggestionProgressOutcome,
  buildSuggestionProgressSummaryText,
  createSuggestionProgressSummaryModel,
  createSuggestionProgressSummaryModelFromLedger,
} from "./SuggestionProgressSummary";
import type { ResultsPanelDeps } from "./SuggestionCardRenderer.types";
import {
  setTaskpaneCleanupVisible,
  setTaskpaneDisableTrackChangesCtaVisible,
  showTaskpaneStatus,
} from "./TaskpaneShellStore";
import {
  INITIAL_RESULTS_PANEL_STATE,
  RESULTS_PANEL_TOAST_DURATION_MS,
  UNDO_DISCARD_LABEL,
} from "./ResultsPanelStore.constants";
import { enqueueWordTask, whenWordTasksIdle } from "./ResolutionQueueStore";
import type { ResultsPanelFilter } from "./ResultsPanelFilters.types";
import {
  buildDiscardToastMessage,
  createCardsFromLedger,
  createInitialCards,
  getResolutionNote,
  restoreDiscardedCards,
  returnToOrigin,
  shiftFailedCounts,
  sortCards,
} from "./ResultsPanelStore.helpers";
import type {
  ResultsPanelCardState,
  ResultsPanelContext,
  ResultsPanelState,
  ResultsPanelToastAction,
  ResolutionOrigin,
  RestoreResultsPanelOptions,
} from "./ResultsPanelStore.types";

let context: ResultsPanelContext = { isSelection: false };
let toastTimer: ReturnType<typeof setTimeout> | undefined;
let toastCounter = 0;

/** Zustand store holding the reactive results-panel state. */
export const useResultsPanelStore = create<ResultsPanelState>()(() => INITIAL_RESULTS_PANEL_STATE);

/** Returns the current public results-panel snapshot. */
export function getResultsPanelState(): ResultsPanelState {
  return useResultsPanelStore.getState();
}

/** Initializes the results-panel store from one pipeline completion payload. */
export function setResultsPanelData(
  suggestions: Suggestion[],
  result: ApplySuggestionsResult,
  chunkErrors: string[],
  isSelection: boolean,
  deps: ResultsPanelDeps
): void {
  const summaryModel = createSuggestionProgressSummaryModel(suggestions, result, chunkErrors);
  const cards = createInitialCards(suggestions, result.failedSuggestions);

  context = { deps, isSelection, summaryModel };
  clearToastTimer();
  useResultsPanelStore.setState(
    {
      activeFilter: "all",
      cards: sortCards(cards),
      summaryText: buildSuggestionProgressSummaryText(summaryModel, isSelection),
      visible: true,
    },
    true
  );

  setTaskpaneDisableTrackChangesCtaVisible(
    result.documentState === "ready-to-disable-track-changes"
  );
}

/**
 * Rebuilds the results panel from review-ledger entries (oldest first): the
 * entry point for showing the author's review of earlier analyses, whether the
 * task pane just reopened or a new analysis completed on top of pending ones.
 *
 * Every entry becomes the card its history implies (see `createCardsFromLedger`),
 * the summary counts them like a live panel, and resolving a restored card goes
 * through `deps` exactly as for a fresh one. The panel's scope is that of the
 * latest entry.
 */
export function restoreResultsPanel(
  entries: readonly LedgerEntry[],
  deps: ResultsPanelDeps,
  options: RestoreResultsPanelOptions = {}
): void {
  const isSelection = entries[entries.length - 1]?.isSelection ?? false;
  const summaryModel = createSuggestionProgressSummaryModelFromLedger(
    entries,
    options.chunkErrors ?? []
  );

  context = { deps, isSelection, summaryModel };
  clearToastTimer();
  useResultsPanelStore.setState(
    {
      activeFilter: "all",
      cards: sortCards(createCardsFromLedger(entries)),
      summaryText: buildSuggestionProgressSummaryText(summaryModel, isSelection),
      visible: true,
    },
    true
  );

  if (options.disableTrackChangesCtaVisible !== undefined) {
    setTaskpaneDisableTrackChangesCtaVisible(options.disableTrackChangesCtaVisible);
  }
}

/** Clears the panel back to its initial hidden state. */
export function resetResultsPanelState(): void {
  context = { isSelection: false };
  clearToastTimer();
  useResultsPanelStore.setState(INITIAL_RESULTS_PANEL_STATE, true);
}

/** Hides the panel while preserving the last rendered card snapshot. */
export function hideResultsPanel(): void {
  useResultsPanelStore.setState({ visible: false });
}

/** Shows the panel again with the cards it held, if it held any (an analysis ended without results). */
export function revealResultsPanel(): void {
  if (useResultsPanelStore.getState().cards.length > 0) {
    useResultsPanelStore.setState({ visible: true });
  }
}

/** Selects which chip filter the user wants applied to the visible cards. */
export function setResultsPanelFilter(filter: ResultsPanelFilter): void {
  useResultsPanelStore.setState({ activeFilter: filter });
}

/** Toggles the feedback accordion for one card. */
export function toggleResultsPanelFeedback(cardId: string): void {
  updateResultsPanelCards((cards) =>
    cards.map((card) =>
      card.suggestion.id === cardId ? { ...card, feedbackOpen: !card.feedbackOpen } : card
    )
  );
}

/** Updates the free-text feedback comment for one card. */
export function setResultsPanelFeedbackComment(cardId: string, feedbackComment: string): void {
  updateResultsPanelCards((cards) =>
    cards.map((card) => (card.suggestion.id === cardId ? { ...card, feedbackComment } : card))
  );
}

/**
 * Shows a temporary floating notice, replacing any on screen. With an action
 * the author can answer it (for example "Deshacer") until it disappears.
 */
export function showResultsPanelToast(message: string, action?: ResultsPanelToastAction): void {
  clearToastTimer();
  toastCounter += 1;
  useResultsPanelStore.setState({
    toast: { id: toastCounter, message, ...(action ? { action } : {}) },
  });
  toastTimer = setTimeout(dismissResultsPanelToast, RESULTS_PANEL_TOAST_DURATION_MS);
}

/** Removes the notice on screen, if any. */
export function dismissResultsPanelToast(): void {
  clearToastTimer();
  if (useResultsPanelStore.getState().toast) {
    useResultsPanelStore.setState({ toast: undefined });
  }
}

/** Discards one not-applied card: gone from the list and the review memory, undoable for a few seconds. */
export function discardResultsPanelSuggestion(cardId: string): void {
  discardResultsPanelCards([cardId]);
}

/** Discards every not-applied card at once. */
export function discardResultsPanelFailures(): void {
  const failedIds: string[] = [];
  for (const card of useResultsPanelStore.getState().cards) {
    if (card.cardGroup === "failed") {
      failedIds.push(card.suggestion.id);
    }
  }
  discardResultsPanelCards(failedIds);
}

/** Handles safe navigation feedback for one suggestion card. */
export async function navigateResultsPanelSuggestion(cardId: string): Promise<void> {
  const deps = context.deps;
  const card = findResultsPanelCard(cardId);
  if (!deps || !card || card.isFailed) {
    return;
  }

  const navigationResult = await deps.navigateToText(card.suggestion);
  const navigationNote = getNavigationNote(navigationResult);

  updateResultsPanelCards((cards) =>
    cards.map((entry) => (entry.suggestion.id === cardId ? { ...entry, navigationNote } : entry))
  );
}

/** Handles an accept action while preserving legacy workflow semantics. */
export async function acceptResultsPanelSuggestion(cardId: string): Promise<void> {
  await resolveResultsPanelSuggestion(cardId, "accept");
}

/** Handles a reject action while preserving legacy workflow semantics. */
export async function rejectResultsPanelSuggestion(cardId: string): Promise<void> {
  await resolveResultsPanelSuggestion(cardId, "reject");
}

/**
 * Resolves once every queued Accept/Reject has settled. Actions that also touch
 * Word (analysis, cleanup, disabling Track Changes, clearing the review memory)
 * await it first, so Word sees host operations in the order the author clicked.
 */
export function whenResultsPanelResolutionsIdle(): Promise<void> {
  return whenWordTasksIdle();
}

/**
 * Queues host work that must reach Word before any later click, on the same
 * serial queue as Accept/Reject (for example, inserting an apply batch's
 * comments right after the results are shown).
 */
export function queueResultsPanelWordTask(task: () => Promise<void>): Promise<void> {
  return enqueueWordTask(task);
}

function clearToastTimer(): void {
  if (toastTimer !== undefined) {
    clearTimeout(toastTimer);
    toastTimer = undefined;
  }
}

function discardResultsPanelCards(cardIds: readonly string[]): void {
  const wanted = new Set(cardIds);
  const cardsBefore = useResultsPanelStore.getState().cards;
  const discarded = cardsBefore.filter(
    (card) => wanted.has(card.suggestion.id) && card.cardGroup === "failed"
  );
  if (discarded.length === 0) {
    return;
  }

  const panel = context;
  const deps = panel.deps;
  const removing = new Set(discarded.map((card) => card.suggestion.id));
  const removed = (deps?.discardSuggestions([...removing]) ?? Promise.resolve([])).catch(() => []);
  if (panel.summaryModel) {
    shiftFailedCounts(panel.summaryModel, discarded, -1);
  }
  updateResultsPanelCards((cards) => cards.filter((card) => !removing.has(card.suggestion.id)));

  let undone = false;
  showResultsPanelToast(buildDiscardToastMessage(discarded.length), {
    label: UNDO_DISCARD_LABEL,
    run: () => {
      // The panel was replaced meanwhile: these cards belong to a review that no longer shows.
      if (undone || context !== panel) {
        return;
      }
      undone = true;
      if (panel.summaryModel) {
        shiftFailedCounts(panel.summaryModel, discarded, 1);
      }
      updateResultsPanelCards((cards) =>
        restoreDiscardedCards(
          cards,
          discarded,
          cardsBefore.map((card) => card.suggestion.id)
        )
      );
      dismissResultsPanelToast();
      void removed.then((entries) => deps?.reinstateSuggestions(entries)).catch(() => undefined);
    },
  });
}

function findResultsPanelCard(cardId: string): ResultsPanelCardState | undefined {
  return useResultsPanelStore.getState().cards.find((card) => card.suggestion.id === cardId);
}

function getNavigationNote(result: SuggestionNavigationResult): string | undefined {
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
function resolveResultsPanelSuggestion(cardId: string, action: "accept" | "reject"): Promise<void> {
  const deps = context.deps;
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

  const panel = context;
  return enqueueWordTask(() =>
    certifyResolution(deps, card, action, feedbackComment, { panel, previousGroup, followerIds })
  );
}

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
  const isStale = (): boolean => context !== origin.panel;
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

  if (context.summaryModel) {
    applySuggestionProgressOutcome(context.summaryModel, cardId, result.status);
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

function getFeedbackComment(cardId: string): string | undefined {
  const feedbackComment = findResultsPanelCard(cardId)?.feedbackComment.trim();
  return feedbackComment && feedbackComment.length > 0 ? feedbackComment : undefined;
}

function updateResultsPanelCards(
  updater: (cards: readonly ResultsPanelCardState[]) => ResultsPanelCardState[]
): void {
  useResultsPanelStore.setState((state) => {
    const cards = updater(state.cards);
    const summaryText = context.summaryModel
      ? buildSuggestionProgressSummaryText(context.summaryModel, context.isSelection)
      : state.summaryText;

    return {
      cards: sortCards(cards),
      summaryText,
    };
  });
}
