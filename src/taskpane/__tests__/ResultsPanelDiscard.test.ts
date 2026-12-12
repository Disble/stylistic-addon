import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import type { DiscardedLedgerEntry, LedgerEntry } from "../../domain/review/ReviewLedger";
import {
  discardResultsPanelFailures,
  discardResultsPanelSuggestion,
  dismissResultsPanelToast,
  getResultsPanelState,
  resetResultsPanelState,
  restoreResultsPanel,
  showResultsPanelToast,
  RESULTS_PANEL_TOAST_DURATION_MS,
} from "../ResultsPanelStore";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import { resetTaskpaneShellState } from "../TaskpaneShellStore";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Builds a ledger entry for one suggestion with the given review outcome. */
function entry(
  id: string,
  review: LedgerEntry["review"],
  overrides: Partial<LedgerEntry> = {}
): LedgerEntry {
  return {
    analysisId: "analysis-1",
    recordedAt: "2026-12-09T10:00:00.000Z",
    isSelection: false,
    suggestion: makeSuggestion({ id }),
    review,
    ...overrides,
  };
}

/** Builds a ledger entry whose suggestion could not be located in the text. */
const notFound = (id: string) =>
  entry(id, { kind: "apply-failed", reason: "not-found", message: "no encontrado" });
/** Builds a ledger entry whose suggestion failed to apply for a reason other than not-found. */
const otherFailure = (id: string) =>
  entry(id, { kind: "apply-failed", reason: "command-error", message: "falló" });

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

/** Lists the suggestion ids of the cards the panel shows, in order. */
const ids = () => getResultsPanelState().cards.map((card) => card.suggestion.id);
/** Lists each shown card as `id:group`, to assert where it sits. */
const groups = () =>
  getResultsPanelState().cards.map((card) => `${card.suggestion.id}:${card.cardGroup}`);

describe("results panel groups", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
  });

  it("puts every failed card, whatever its reason, in the failed group after the processed ones", () => {
    restoreResultsPanel(
      [
        notFound("nf"),
        otherFailure("other"),
        entry("done", { kind: "resolved", action: "accept" }),
        entry("closed", { kind: "closed", status: "resolved-outside-stylistic" }),
        entry("todo", { kind: "pending" }),
      ],
      makeDeps()
    );

    expect(groups()).toEqual([
      "todo:active",
      "done:processed",
      "closed:processed",
      "nf:failed",
      "other:failed",
    ]);
  });
});

describe("discarding not-applied cards", () => {
  beforeEach(() => {
    vi.useFakeTimers();
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
    vi.useRealTimers();
  });

  function seed(deps: ResultsPanelDeps = makeDeps()): void {
    restoreResultsPanel(
      [
        entry("todo", { kind: "pending" }),
        notFound("nf-1"),
        otherFailure("other"),
        entry("done", { kind: "resolved", action: "reject" }),
        notFound("nf-2"),
      ],
      deps
    );
  }

  it("discards one not-applied card and tells the ledger", () => {
    const deps = makeDeps();
    seed(deps);

    discardResultsPanelSuggestion("nf-1");

    expect(ids()).toEqual(["todo", "done", "other", "nf-2"]);
    expect(deps.discardSuggestions).toHaveBeenCalledExactlyOnceWith(["nf-1"]);
  });

  it("announces one discarded card in the singular", () => {
    seed();

    discardResultsPanelSuggestion("other");

    expect(getResultsPanelState().toast).toMatchObject({
      message: "1 sugerencia descartada",
      action: { label: "Deshacer" },
    });
  });

  it("discards every not-applied card at once and announces the plural", () => {
    const deps = makeDeps();
    seed(deps);

    discardResultsPanelFailures();

    expect(ids()).toEqual(["todo", "done"]);
    expect(deps.discardSuggestions).toHaveBeenCalledExactlyOnceWith(["nf-1", "other", "nf-2"]);
    expect(getResultsPanelState().toast?.message).toBe("3 sugerencias descartadas");
  });

  it("ignores a card that is not a not-applied one", () => {
    const deps = makeDeps();
    seed(deps);

    discardResultsPanelSuggestion("todo");
    discardResultsPanelSuggestion("done");
    discardResultsPanelSuggestion("missing");

    expect(ids()).toEqual(["todo", "done", "nf-1", "other", "nf-2"]);
    expect(deps.discardSuggestions).not.toHaveBeenCalled();
    expect(getResultsPanelState().toast).toBeUndefined();
  });

  it("drops the discarded cards from the summary counts", () => {
    seed();
    expect(getResultsPanelState().summaryText).toContain("2 no encontrada(s) en el texto.");
    expect(getResultsPanelState().summaryText).toContain("1 no pudo/pudieron aplicarse.");

    discardResultsPanelFailures();

    expect(getResultsPanelState().summaryText).not.toContain("no encontrada(s)");
    expect(getResultsPanelState().summaryText).not.toContain("no pudo/pudieron");
  });

  it("brings the cards back in their place, and the ledger entries unchanged, on undo", async () => {
    const removed: DiscardedLedgerEntry[] = [{ index: 1, entry: notFound("nf-1") }];
    const deps = makeDeps({ discardSuggestions: vi.fn().mockResolvedValue(removed) });
    seed(deps);
    const before = groups();
    const summaryBefore = getResultsPanelState().summaryText;

    discardResultsPanelFailures();
    getResultsPanelState().toast?.action?.run();
    await vi.advanceTimersByTimeAsync(0);

    expect(groups()).toEqual(before);
    expect(getResultsPanelState().summaryText).toBe(summaryBefore);
    expect(deps.reinstateSuggestions).toHaveBeenCalledExactlyOnceWith(removed);
    expect(getResultsPanelState().toast).toBeUndefined();
  });

  it("undoes only once", async () => {
    const deps = makeDeps();
    seed(deps);

    discardResultsPanelSuggestion("nf-1");
    const toast = getResultsPanelState().toast;
    toast?.action?.run();
    toast?.action?.run();
    await vi.advanceTimersByTimeAsync(0);

    expect(ids()).toEqual(["todo", "done", "nf-1", "other", "nf-2"]);
    expect(deps.reinstateSuggestions).toHaveBeenCalledTimes(1);
  });

  it("does not bring cards back into a panel that was replaced meanwhile", async () => {
    const deps = makeDeps();
    seed(deps);
    discardResultsPanelSuggestion("nf-1");
    const staleUndo = getResultsPanelState().toast?.action;

    restoreResultsPanel([entry("fresh", { kind: "pending" })], deps);
    expect(getResultsPanelState().toast).toBeUndefined();
    staleUndo?.run();
    await vi.advanceTimersByTimeAsync(0);

    expect(ids()).toEqual(["fresh"]);
    expect(deps.reinstateSuggestions).not.toHaveBeenCalled();
  });

  it("makes the toast disappear after a few seconds", () => {
    seed();
    discardResultsPanelSuggestion("nf-1");

    vi.advanceTimersByTime(RESULTS_PANEL_TOAST_DURATION_MS - 1);
    expect(getResultsPanelState().toast).toBeDefined();
    vi.advanceTimersByTime(1);

    expect(getResultsPanelState().toast).toBeUndefined();
  });

  it("restarts the timer when a newer toast replaces the one on screen", () => {
    showResultsPanelToast("primero");
    vi.advanceTimersByTime(RESULTS_PANEL_TOAST_DURATION_MS - 100);

    showResultsPanelToast("segundo");
    vi.advanceTimersByTime(200);

    expect(getResultsPanelState().toast?.message).toBe("segundo");
    dismissResultsPanelToast();
    expect(getResultsPanelState().toast).toBeUndefined();
  });

  it("shows a notice without an action", () => {
    showResultsPanelToast("Empezó una revisión nueva.");

    expect(getResultsPanelState().toast).toMatchObject({ message: "Empezó una revisión nueva." });
    expect(getResultsPanelState().toast?.action).toBeUndefined();
  });
});
