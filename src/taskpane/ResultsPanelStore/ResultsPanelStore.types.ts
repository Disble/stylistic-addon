import type { SuggestionApplicationFailure } from "../../domain/DocumentApplication.types";
import type { Suggestion, SuggestionState } from "../../domain/suggestion/Suggestion.types";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import type { SuggestionProgressSummaryModel } from "../SuggestionProgressSummary";
import type { ResultsPanelFilter } from "../ResultsPanelFilters";

/** High-level lifecycle group used to order result cards. */
export type ResultsCardGroup = "active" | "processed" | "failed";

/** Presentation state for one rendered suggestion card. */
export type ResultsPanelCardState = Readonly<{
  cardGroup: ResultsCardGroup;
  feedbackComment: string;
  feedbackOpen: boolean;
  failure?: SuggestionApplicationFailure;
  hideActions: boolean;
  isFailed: boolean;
  isNotFoundFailure: boolean;
  isResolving: boolean;
  navigationNote?: string;
  resolutionNote?: string;
  state: SuggestionState;
  suggestion: Suggestion;
}>;

/** A button on a toast, such as "Deshacer". */
export type ResultsPanelToastAction = Readonly<{
  label: string;
  run: () => void;
}>;

/** A temporary floating notice. A new `id` is a new notice, even with the same text. */
type ResultsPanelToast = Readonly<{
  id: number;
  message: string;
  action?: ResultsPanelToastAction;
}>;

/** Root Zustand state for the taskpane results panel. */
export type ResultsPanelState = Readonly<{
  activeFilter: ResultsPanelFilter;
  cards: readonly ResultsPanelCardState[];
  summaryText: string;
  toast?: ResultsPanelToast;
  visible: boolean;
}>;

/** Private dependencies and summary model used by panel actions. */
export type ResultsPanelContext = {
  deps?: ResultsPanelDeps;
  isSelection: boolean;
  summaryModel?: SuggestionProgressSummaryModel;
};

/** Mutable bookkeeping shared by the panel actions. */
export type ResultsPanelSession = {
  /** Dependencies and summary of the review currently shown. */
  context: ResultsPanelContext;
  /** Timer that dismisses the toast on screen, if any. */
  toastTimer: ReturnType<typeof setTimeout> | undefined;
  /** Counter that gives each toast a distinct id. */
  toastCounter: number;
};

/** Optional extras when the panel is rebuilt from review-ledger entries. */
export type RestoreResultsPanelOptions = Readonly<{
  /** Chunk-level analysis errors to mention in the summary. */
  chunkErrors?: readonly string[];
  /** Shows the "disable Track Changes" CTA; left untouched when omitted. */
  disableTrackChangesCtaVisible?: boolean;
}>;

/** Where a card was when the author clicked, so an unconfirmed resolution can put it back. */
export type ResolutionOrigin = Readonly<{
  /** The panel context at click time; a different one means the panel was replaced. */
  panel: ResultsPanelContext;
  previousGroup: ResultsCardGroup;
  /** The cards that followed it at click time, nearest first. */
  followerIds: readonly string[];
}>;
