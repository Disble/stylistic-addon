import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import type { LedgerEntry } from "../../domain/review/ReviewLedger";
import {
  discardResultsPanelSuggestion,
  dismissResultsPanelToast,
  getResultsPanelState,
  navigateResultsPanelSuggestion,
  resetResultsPanelState,
  restoreResultsPanel,
  setResultsPanelFeedbackComment,
  useResultsPanelStore,
  toggleResultsPanelFeedback,
} from "../ResultsPanelStore";

import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import { resetTaskpaneShellState } from "../TaskpaneShellStore";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Builds a ledger entry for one suggestion with the given review outcome. */
function entry(id: string, review: LedgerEntry["review"]): LedgerEntry {
  return {
    analysisId: "analysis-1",
    recordedAt: "2026-12-09T10:00:00.000Z",
    isSelection: false,
    suggestion: makeSuggestion({ id }),
    review,
  };
}

/** Builds the panel dependencies with resolved doubles, letting a test override any of them. */
function makeDeps(overrides: Partial<ResultsPanelDeps> = {}): ResultsPanelDeps {
  return {
    navigateToText: vi.fn().mockResolvedValue({ status: "navigated" }),
    acceptSuggestion: vi.fn(),
    rejectSuggestion: vi.fn(),
    discardSuggestions: vi.fn().mockResolvedValue([]),
    reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
    ...overrides,
  };
}

/** Finds one card of the panel by suggestion id, failing the test when it is missing. */
function cardOf(id: string) {
  const card = getResultsPanelState().cards.find((candidate) => candidate.suggestion.id === id);
  if (!card) {
    throw new Error(`Missing card ${id}`);
  }
  return card;
}

/** Restores a panel with one pending card and one not-applied card. */
function showPendingAndFailed(deps: ResultsPanelDeps): void {
  restoreResultsPanel(
    [
      entry("p", { kind: "pending" }),
      entry("f", { kind: "apply-failed", reason: "not-found", message: "no encontrado" }),
    ],
    deps
  );
}

describe("results panel card actions", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
  });

  it("opens and closes the feedback of only the card it names", () => {
    showPendingAndFailed(makeDeps());

    toggleResultsPanelFeedback("p");
    expect(cardOf("p").feedbackOpen).toBe(true);
    expect(cardOf("f").feedbackOpen).toBe(false);

    toggleResultsPanelFeedback("p");
    expect(cardOf("p").feedbackOpen).toBe(false);
  });

  it("stores the feedback comment on only the card it names", () => {
    showPendingAndFailed(makeDeps());

    setResultsPanelFeedbackComment("p", "mejor así");

    expect(cardOf("p").feedbackComment).toBe("mejor así");
    expect(cardOf("f").feedbackComment).toBe("");
  });

  it("does nothing when asked to dismiss a notice that is not on screen", () => {
    showPendingAndFailed(makeDeps());
    const before = getResultsPanelState();

    dismissResultsPanelToast();

    expect(getResultsPanelState()).toBe(before);
  });

  it("restores an empty ledger as a visible panel scoped to the whole document", () => {
    restoreResultsPanel([], makeDeps());

    expect(getResultsPanelState().visible).toBe(true);
    expect(getResultsPanelState().cards).toEqual([]);
  });
});

describe("results panel navigation", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
  });

  it("leaves no note when Word navigates to the suggestion", async () => {
    const deps = makeDeps();
    showPendingAndFailed(deps);

    await navigateResultsPanelSuggestion("p");

    expect(deps.navigateToText).toHaveBeenCalledWith(expect.objectContaining({ id: "p" }));
    expect(cardOf("p").navigationNote).toBeUndefined();
  });

  it("tells the author when the suggestion cannot be located safely", async () => {
    const deps = makeDeps({
      navigateToText: vi
        .fn()
        .mockResolvedValue({ status: "not-found", reason: "anchor-not-found" }),
    });
    showPendingAndFailed(deps);

    await navigateResultsPanelSuggestion("p");

    expect(cardOf("p").navigationNote).toBe("(no se pudo ubicar la sugerencia de forma segura)");
    expect(cardOf("f").navigationNote).toBeUndefined();
  });

  it("does not navigate for a not-applied card, an unknown card or a panel without dependencies", async () => {
    const deps = makeDeps();
    showPendingAndFailed(deps);

    await navigateResultsPanelSuggestion("f");
    await navigateResultsPanelSuggestion("missing");
    resetResultsPanelState();
    await navigateResultsPanelSuggestion("p");

    expect(deps.navigateToText).not.toHaveBeenCalled();
  });
});

describe("results panel discard edge cases", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
    vi.useFakeTimers();
  });

  afterEach(() => {
    vi.useRealTimers();
    resetResultsPanelState();
  });

  it("still reinstates, with nothing, when the review memory could not remove the card", async () => {
    const deps = makeDeps({
      discardSuggestions: vi.fn().mockRejectedValue(new Error("sin memoria")),
    });
    showPendingAndFailed(deps);

    discardResultsPanelSuggestion("f");
    getResultsPanelState().toast?.action?.run();
    await vi.advanceTimersByTimeAsync(0);

    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["p", "f"]);
    expect(deps.reinstateSuggestions).toHaveBeenCalledWith([]);
  });

  it("keeps the undone cards on screen when the review memory cannot reinstate them", async () => {
    const deps = makeDeps({
      reinstateSuggestions: vi.fn().mockRejectedValue(new Error("sin memoria")),
    });
    showPendingAndFailed(deps);

    discardResultsPanelSuggestion("f");
    getResultsPanelState().toast?.action?.run();
    await vi.advanceTimersByTimeAsync(0);

    expect(deps.reinstateSuggestions).toHaveBeenCalledOnce();
    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["p", "f"]);
  });

  it("discards and undoes cards left on screen by a panel that has no dependencies or summary", () => {
    showPendingAndFailed(makeDeps());
    const leftover = getResultsPanelState().cards;
    resetResultsPanelState();
    useResultsPanelStore.setState({ cards: leftover });

    discardResultsPanelSuggestion("f");
    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["p"]);

    getResultsPanelState().toast?.action?.run();
    expect(getResultsPanelState().cards.map((card) => card.suggestion.id)).toEqual(["p", "f"]);
  });
});
