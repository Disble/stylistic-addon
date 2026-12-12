import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import type { LedgerEntry, LedgerReviewRecord } from "../../domain/review/ReviewLedger";
import { computeResultsPanelChipCounts } from "../ResultsPanelFilters";
import {
  acceptResultsPanelSuggestion,
  getResultsPanelState,
  resetResultsPanelState,
  restoreResultsPanel,
} from "../ResultsPanelStore";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import { getTaskpaneShellState, resetTaskpaneShellState } from "../TaskpaneShellStore";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Builds a ledger entry for one suggestion with the given review outcome. */
function entry(
  id: string,
  review: LedgerReviewRecord,
  overrides: Partial<LedgerEntry> = {}
): LedgerEntry {
  const suggestion = makeSuggestion({ id });
  return {
    analysisId: "analysis-1",
    recordedAt: "2026-12-09T10:00:00.000Z",
    isSelection: false,
    suggestion,
    review,
    ...overrides,
  };
}

/** Builds panel dependencies whose actions are resolved doubles. */
function makeDeps(): ResultsPanelDeps {
  return {
    navigateToText: vi.fn().mockResolvedValue({ status: "navigated" }),
    discardSuggestions: vi.fn().mockResolvedValue([]),
    reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
    acceptSuggestion: vi.fn().mockResolvedValue({
      status: "accepted",
      trackedChangesAffected: 1,
      commentDeleted: true,
      pendingAfter: {
        pendingStylisticArtifacts: 0,
        hasPendingStylisticArtifacts: false,
        trackChangesActive: true,
      },
      documentState: "pending-review",
      feedbackStatus: "sent",
      taskpaneState: {
        documentState: "pending-review",
        showDisableTrackChangesCta: false,
        showCleanupSection: false,
      },
    }),
    rejectSuggestion: vi.fn(),
  };
}

/** Returns the card of a suggestion, failing the test when the panel does not hold it. */
function cardOf(id: string) {
  const card = getResultsPanelState().cards.find((candidate) => candidate.suggestion.id === id);
  if (!card) {
    throw new Error(`Missing card ${id}`);
  }
  return card;
}

describe("restoreResultsPanel", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
  });

  it("shows pending and resolution-requested entries as active cards with actions", () => {
    restoreResultsPanel(
      [
        entry("p", { kind: "pending" }),
        entry("r", { kind: "resolution-requested", action: "accept" }),
      ],
      makeDeps()
    );

    expect(getResultsPanelState().visible).toBe(true);
    for (const id of ["p", "r"]) {
      expect(cardOf(id)).toMatchObject({
        cardGroup: "active",
        state: "pending",
        hideActions: false,
        isFailed: false,
        isResolving: false,
        feedbackComment: "",
        feedbackOpen: false,
      });
    }
  });

  it("shows an apply-failed entry exactly like a failed apply: every failure sits in the failed group", () => {
    restoreResultsPanel(
      [
        entry("nf", {
          kind: "apply-failed",
          reason: "not-found",
          message: "no está",
          stage: "anchor",
        }),
        entry("ce", { kind: "apply-failed", reason: "command-error", message: "boom" }),
      ],
      makeDeps()
    );

    expect(cardOf("nf")).toMatchObject({
      cardGroup: "failed",
      hideActions: true,
      isFailed: true,
      isNotFoundFailure: true,
      state: "pending",
      failure: {
        reason: "not-found",
        message: "no está",
        locateFailure: { stage: "anchor" },
        suggestion: { id: "nf" },
      },
    });
    expect(cardOf("ce")).toMatchObject({
      cardGroup: "failed",
      hideActions: true,
      isFailed: true,
      isNotFoundFailure: false,
    });
    expect(cardOf("ce").failure?.locateFailure).toBeUndefined();
  });

  it("shows resolved entries as processed accepted/rejected cards", () => {
    restoreResultsPanel(
      [
        entry("a", { kind: "resolved", action: "accept" }),
        entry("j", { kind: "resolved", action: "reject" }),
      ],
      makeDeps()
    );

    expect(cardOf("a")).toMatchObject({
      cardGroup: "processed",
      state: "accepted",
      hideActions: true,
    });
    expect(cardOf("j")).toMatchObject({
      cardGroup: "processed",
      state: "rejected",
      hideActions: true,
    });
  });

  it("shows closed entries with the state and note the store gives them after that outcome", () => {
    restoreResultsPanel(
      [
        entry("i", { kind: "closed", status: "identity-lost" }),
        entry("m", { kind: "closed", status: "ambiguous-location" }),
        entry("x", { kind: "closed", status: "mixed-group" }),
        entry("c", { kind: "closed", status: "cc-not-found" }),
      ],
      makeDeps()
    );

    expect(cardOf("i")).toMatchObject({
      cardGroup: "processed",
      state: "identity-lost",
      hideActions: true,
      resolutionNote: "(metadata inconsistente; reanalizá la sugerencia)",
    });
    expect(cardOf("m")).toMatchObject({
      state: "ambiguous-location",
      resolutionNote: "(resolución ambigua; reanalizá la sugerencia)",
    });
    expect(cardOf("x")).toMatchObject({
      state: "mixed-group",
      resolutionNote: "(resolución ambigua; reanalizá la sugerencia)",
    });
    expect(cardOf("c")).toMatchObject({
      cardGroup: "processed",
      state: "error",
      hideActions: true,
      resolutionNote: "(aplicación falló)",
    });
  });

  it("shows a suggestion resolved outside Stylistic as a processed card with a visible note", () => {
    restoreResultsPanel(
      [entry("o", { kind: "closed", status: "resolved-outside-stylistic" })],
      makeDeps()
    );

    expect(cardOf("o")).toMatchObject({
      cardGroup: "processed",
      hideActions: true,
      isFailed: false,
      state: "unobservable",
      resolutionNote: "Resuelta fuera de Stylistic.",
    });
  });

  it("orders cards active, processed, not-found and counts the summary from the entries", () => {
    restoreResultsPanel(
      [
        entry("done", { kind: "resolved", action: "accept" }),
        entry("nf", { kind: "apply-failed", reason: "not-found", message: "m" }),
        entry("a1", { kind: "pending" }),
        entry("a2", { kind: "pending" }),
        entry("out", { kind: "closed", status: "resolved-outside-stylistic" }),
      ],
      makeDeps()
    );

    const state = getResultsPanelState();
    expect(state.cards.map((card) => card.suggestion.id)).toEqual([
      "a1",
      "a2",
      "done",
      "out",
      "nf",
    ]);
    expect(state.summaryText).toBe(
      "Te faltan 2 de 4 sugerencias aplicadas por revisar. 2 ya resueltas. 1 no encontrada(s) en el texto."
    );
    expect(state.activeFilter).toBe("all");
    expect(computeResultsPanelChipCounts(state.cards)).toMatchObject({
      all: 5,
      medium: 2,
      accepted: 1,
      failed: 2,
    });
  });

  it("prefixes the summary with the selection scope of the latest entry", () => {
    restoreResultsPanel(
      [
        entry("old", { kind: "pending" }, { isSelection: false }),
        entry("new", { kind: "pending" }, { analysisId: "analysis-2", isSelection: true }),
      ],
      makeDeps()
    );

    expect(getResultsPanelState().summaryText).toMatch(/^Sobre selección — /);
  });

  it("keeps resolving restored cards through the deps and updates the summary", async () => {
    const deps = makeDeps();
    restoreResultsPanel([entry("p", { kind: "pending" }), entry("q", { kind: "pending" })], deps);

    await acceptResultsPanelSuggestion("p");

    expect(deps.acceptSuggestion).toHaveBeenCalledWith(
      expect.objectContaining({ id: "p" }),
      undefined
    );
    expect(cardOf("p")).toMatchObject({ cardGroup: "processed", state: "accepted" });
    expect(getResultsPanelState().summaryText).toBe(
      "Te faltan 1 de 2 sugerencias aplicadas por revisar. 1 ya resuelta."
    );
  });

  it("shows chunk errors and the Track Changes CTA only when the caller says so", () => {
    restoreResultsPanel([entry("p", { kind: "pending" })], makeDeps(), {
      chunkErrors: ["fragmento 2 falló"],
      disableTrackChangesCtaVisible: true,
    });

    expect(getResultsPanelState().summaryText).toContain("1 fragmento(s) con error.");
    expect(getTaskpaneShellState().disableTrackChangesCtaVisible).toBe(true);
  });
});
