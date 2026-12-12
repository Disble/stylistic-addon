import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import type { LedgerEntry } from "../../domain/review/ReviewLedger";
import { selectIsReviewFinished } from "../ResultsPanelFilters";
import {
  getResultsPanelState,
  hideResultsPanel,
  resetResultsPanelState,
  restoreResultsPanel,
} from "../ResultsPanelStore";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import { resetTaskpaneShellState } from "../TaskpaneShellStore";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Builds a ledger entry for one suggestion with the given review outcome. */
function entry(id: string, review: LedgerEntry["review"]): LedgerEntry {
  return {
    analysisId: "a1",
    recordedAt: "2026-12-09T10:00:00.000Z",
    isSelection: false,
    suggestion: makeSuggestion({ id }),
    review,
  };
}

/** Builds panel dependencies whose actions are all doubles. */
const deps = (): ResultsPanelDeps => ({
  navigateToText: vi.fn(),
  acceptSuggestion: vi.fn(),
  rejectSuggestion: vi.fn(),
  discardSuggestions: vi.fn().mockResolvedValue([]),
  reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
});

/** Restores the panel from the entries and reports whether the review counts as finished. */
function finished(entries: LedgerEntry[]): boolean {
  restoreResultsPanel(entries, deps());
  return selectIsReviewFinished(getResultsPanelState());
}

describe("selectIsReviewFinished", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
  });

  it("is not finished without cards", () => {
    expect(selectIsReviewFinished(getResultsPanelState())).toBe(false);
  });

  it("is not finished while a card is left to review", () => {
    expect(
      finished([
        entry("a", { kind: "pending" }),
        entry("b", { kind: "resolved", action: "accept" }),
      ])
    ).toBe(false);
  });

  it("is finished when every card is reviewed", () => {
    expect(
      finished([
        entry("a", { kind: "resolved", action: "accept" }),
        entry("b", { kind: "resolved", action: "reject" }),
        entry("c", { kind: "closed", status: "resolved-outside-stylistic" }),
      ])
    ).toBe(true);
  });

  it("is finished with only not-applied cards left", () => {
    expect(
      finished([
        entry("a", { kind: "resolved", action: "accept" }),
        entry("f", { kind: "apply-failed", reason: "not-found", message: "m" }),
      ])
    ).toBe(true);
    expect(
      finished([entry("f", { kind: "apply-failed", reason: "command-error", message: "m" })])
    ).toBe(true);
  });

  it("is not finished while the panel is hidden for a running analysis", () => {
    restoreResultsPanel([entry("a", { kind: "resolved", action: "accept" })], deps());
    hideResultsPanel();

    expect(selectIsReviewFinished(getResultsPanelState())).toBe(false);
  });
});
