import type { ProfileStatus } from "../../domain/analysis/Analysis.types";
import type { ApplySuggestionsResult } from "../../domain/DocumentApplication.types";
import type { LedgerEntry } from "../../domain/review/ReviewLedger";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";
import { whenWordTasksIdle, enqueueWordTask } from "../ResolutionQueueStore";
import type { ResultsPanelFilter } from "../ResultsPanelFilters";
import {
  buildSuggestionProgressSummaryText,
  createSuggestionProgressSummaryModel,
  createSuggestionProgressSummaryModelFromLedger,
} from "../SuggestionProgressSummary";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import { setTaskpaneDisableTrackChangesCtaVisible } from "../TaskpaneShellStore";
import {
  INITIAL_RESULTS_PANEL_STATE,
  RESULTS_PANEL_SESSION,
  RESULTS_PANEL_STRIP_FOLD_MS,
  RESULTS_PANEL_STRIP_VISIBLE_MS,
  RESULTS_PANEL_TOAST_DURATION_MS,
  UNDO_DISCARD_LABEL,
  useResultsPanelStore,
} from "./ResultsPanelStore.constants";
import {
  buildDiscardToastMessage,
  clearStripTimer,
  clearToastTimer,
  createCardsFromLedger,
  createInitialCards,
  findResultsPanelCard,
  getNavigationNote,
  resolveResultsPanelSuggestion,
  restoreDiscardedCards,
  shiftFailedCounts,
  sortCards,
  updateResultsPanelCards,
} from "./ResultsPanelStore.helpers";
import type {
  ResultsPanelState,
  ResultsPanelToastAction,
  RestoreResultsPanelOptions,
} from "./ResultsPanelStore.types";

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

  RESULTS_PANEL_SESSION.context = { deps, isSelection, summaryModel };
  clearToastTimer();
  clearStripTimer();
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

  RESULTS_PANEL_SESSION.context = { deps, isSelection, summaryModel };
  clearToastTimer();
  clearStripTimer();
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
  RESULTS_PANEL_SESSION.context = { isSelection: false };
  clearToastTimer();
  clearStripTimer();
  useResultsPanelStore.setState(INITIAL_RESULTS_PANEL_STATE, true);
}

/** Hides the panel while preserving the last rendered card snapshot. */
export function hideResultsPanel(): void {
  dismissResultsPanelStrip();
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
  RESULTS_PANEL_SESSION.toastCounter += 1;
  useResultsPanelStore.setState({
    toast: { id: RESULTS_PANEL_SESSION.toastCounter, message, ...(action ? { action } : {}) },
  });
  RESULTS_PANEL_SESSION.toastTimer = setTimeout(
    dismissResultsPanelToast,
    RESULTS_PANEL_TOAST_DURATION_MS
  );
}

/** Removes the notice on screen, if any. */
export function dismissResultsPanelToast(): void {
  clearToastTimer();
  if (useResultsPanelStore.getState().toast) {
    useResultsPanelStore.setState({ toast: undefined });
  }
}

/**
 * Shows the green summary strip above the results: how many changes were
 * marked and how the style profile stands. It folds away by itself after a few
 * seconds, and a new strip replaces the one on screen.
 */
export function showResultsPanelStrip(
  markedCount: number,
  profile: ProfileStatus | undefined
): void {
  clearStripTimer();
  RESULTS_PANEL_SESSION.stripCounter += 1;
  useResultsPanelStore.setState({
    strip: { id: RESULTS_PANEL_SESSION.stripCounter, markedCount, profile, isFolding: false },
  });
  RESULTS_PANEL_SESSION.stripTimer = setTimeout(() => {
    useResultsPanelStore.setState((state) =>
      state.strip ? { strip: { ...state.strip, isFolding: true } } : state
    );
    RESULTS_PANEL_SESSION.stripTimer = setTimeout(
      dismissResultsPanelStrip,
      RESULTS_PANEL_STRIP_FOLD_MS
    );
  }, RESULTS_PANEL_STRIP_VISIBLE_MS);
}

/** Removes the summary strip on screen, if any. */
export function dismissResultsPanelStrip(): void {
  clearStripTimer();
  if (useResultsPanelStore.getState().strip) {
    useResultsPanelStore.setState({ strip: undefined });
  }
}

/** Discards every not-applied card at once. */
export function discardResultsPanelFailures(): void {
  const failedIds: string[] = [];
  for (const card of useResultsPanelStore.getState().cards) {
    if (card.cardGroup === "failed") {
      failedIds.push(card.suggestion.id);
    }
  }
  discardResultsPanelSuggestion(...failedIds);
}

/** Handles safe navigation feedback for one suggestion card. */
export async function navigateResultsPanelSuggestion(cardId: string): Promise<void> {
  const deps = RESULTS_PANEL_SESSION.context.deps;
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

/**
 * Discards not-applied cards: gone from the list and the review memory, with one
 * toast that can undo it for a few seconds.
 * @param cardIds Ids of the cards to discard; only not-applied (failed) cards are removed.
 */
export function discardResultsPanelSuggestion(...cardIds: readonly string[]): void {
  const wanted = new Set(cardIds);
  const cardsBefore = useResultsPanelStore.getState().cards;
  const discarded = cardsBefore.filter(
    (card) => wanted.has(card.suggestion.id) && card.cardGroup === "failed"
  );
  if (discarded.length === 0) {
    return;
  }

  const panel = RESULTS_PANEL_SESSION.context;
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
      if (undone || RESULTS_PANEL_SESSION.context !== panel) {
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
