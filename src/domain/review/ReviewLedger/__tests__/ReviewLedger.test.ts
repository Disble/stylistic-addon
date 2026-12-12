import { describe, expect, it } from "vitest";

import { ReviewLedger } from "../ReviewLedger";
import { REVIEW_LEDGER_SCHEMA_VERSION } from "../ReviewLedger.constants";
import type { Suggestion } from "../../../suggestion/Suggestion.types";
import type { SuggestionApplicationFailure } from "../../../DocumentApplication.types";

/** Builds a suggestion fixture, overridable per test. */
function suggestion(id: string, overrides: Partial<Suggestion> = {}): Suggestion {
  return {
    id,
    context: `contexto de ${id}`,
    anchor: "de",
    suggestedText: "a",
    justification: "Régimen preposicional.",
    category: "gramática",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/** Builds a not-found apply failure for the given suggestion. */
function notFound(item: Suggestion): SuggestionApplicationFailure {
  return {
    suggestion: item,
    reason: "not-found",
    message: "anchor no encontrado",
    locateFailure: { stage: "context" },
  };
}

/** Records an analysis with the given suggestions and failures in the ledger. */
function record(
  ledger: ReviewLedger,
  analysisId: string,
  items: Suggestion[],
  failures: SuggestionApplicationFailure[] = []
) {
  return ledger.recordAnalysis({
    analysisId,
    isSelection: false,
    recordedAt: "2026-12-09T10:00:00.000Z",
    suggestions: items,
    failures,
  });
}

describe("ReviewLedger.recordAnalysis", () => {
  it("records applied suggestions as pending and failed ones as apply-failed", () => {
    const applied = suggestion("a1");
    const failed = suggestion("a2");

    const snapshot = record(
      ReviewLedger.empty(),
      "analysis-1",
      [applied, failed],
      [notFound(failed)]
    ).toSnapshot();

    expect(snapshot.schemaVersion).toBe(REVIEW_LEDGER_SCHEMA_VERSION);
    expect(snapshot.entries).toEqual([
      {
        analysisId: "analysis-1",
        recordedAt: "2026-12-09T10:00:00.000Z",
        isSelection: false,
        suggestion: applied,
        review: { kind: "pending" },
      },
      {
        analysisId: "analysis-1",
        recordedAt: "2026-12-09T10:00:00.000Z",
        isSelection: false,
        suggestion: failed,
        review: {
          kind: "apply-failed",
          reason: "not-found",
          message: "anchor no encontrado",
          stage: "context",
        },
      },
    ]);
  });

  it("keeps pending entries of earlier analyses and drops their processed and failed entries", () => {
    const first = record(
      ReviewLedger.empty(),
      "analysis-1",
      [suggestion("p1"), suggestion("r1"), suggestion("f1")],
      [notFound(suggestion("f1"))]
    ).recordResolution({ suggestionId: "r1", action: "accept", result: { status: "accepted" } });

    const second = record(first, "analysis-2", [suggestion("n1")]);

    expect(
      second.entries.map((entry) => [entry.suggestion.id, entry.analysisId, entry.review.kind])
    ).toEqual([
      ["p1", "analysis-1", "pending"],
      ["n1", "analysis-2", "pending"],
    ]);
  });

  it("keeps an interrupted resolution of an earlier analysis", () => {
    const first = record(ReviewLedger.empty(), "analysis-1", [
      suggestion("q1"),
    ]).recordResolutionRequest({
      suggestionId: "q1",
      action: "reject",
    });

    const second = record(first, "analysis-2", [suggestion("n1")]);

    expect(second.entries.map((entry) => entry.suggestion.id)).toEqual(["q1", "n1"]);
  });

  it("replaces an earlier entry when the same suggestion id is recorded again", () => {
    const first = record(ReviewLedger.empty(), "analysis-1", [suggestion("s1")]);

    const retried = record(first, "analysis-1", [suggestion("s1", { justification: "otra" })]);

    expect(retried.entries).toHaveLength(1);
    expect(retried.entries[0].suggestion.justification).toBe("otra");
  });
});

describe("ReviewLedger.recordResolution", () => {
  const base = () => record(ReviewLedger.empty(), "analysis-1", [suggestion("s1")]);

  it.each([
    [{ status: "accepted" as const }, "accept" as const, { kind: "resolved", action: "accept" }],
    [{ status: "rejected" as const }, "reject" as const, { kind: "resolved", action: "reject" }],
    [
      { status: "identity-lost" as const },
      "accept" as const,
      { kind: "closed", status: "identity-lost" },
    ],
    [
      { status: "ambiguous-location" as const },
      "accept" as const,
      { kind: "closed", status: "ambiguous-location" },
    ],
    [
      { status: "mixed-group" as const },
      "reject" as const,
      { kind: "closed", status: "mixed-group" },
    ],
    [
      { status: "cc-not-found" as const },
      "accept" as const,
      { kind: "closed", status: "cc-not-found" },
    ],
    [
      { status: "not-found" as const },
      "reject" as const,
      { kind: "closed", status: "cc-not-found" },
    ],
    [{ status: "unobservable" as const }, "accept" as const, { kind: "pending" }],
    [
      { status: "error" as const, errorPhase: "locate" as const },
      "accept" as const,
      { kind: "pending" },
    ],
    [
      { status: "error" as const, errorPhase: "observe-before" as const },
      "accept" as const,
      { kind: "pending" },
    ],
    [
      { status: "error" as const, errorPhase: "cleanup-metadata" as const },
      "reject" as const,
      { kind: "resolution-requested", action: "reject" },
    ],
    [
      { status: "error" as const },
      "accept" as const,
      { kind: "resolution-requested", action: "accept" },
    ],
  ])("maps %o (%s) to %o", (result, action, expected) => {
    const ledger = base().recordResolution({ suggestionId: "s1", action, result });

    expect(ledger.entries[0].review).toEqual(expected);
  });

  it("leaves the ledger unchanged for an unknown suggestion id", () => {
    const ledger = base();

    expect(
      ledger.recordResolution({
        suggestionId: "zz",
        action: "accept",
        result: { status: "accepted" },
      })
    ).toBe(ledger);
  });

  it("records a resolution request", () => {
    const ledger = base().recordResolutionRequest({ suggestionId: "s1", action: "reject" });

    expect(ledger.entries[0].review).toEqual({ kind: "resolution-requested", action: "reject" });
  });
});

describe("ReviewLedger.reconcile", () => {
  it("settles entries against the suggestion ids whose content control is still in Word", () => {
    const ledger = record(
      ReviewLedger.empty(),
      "analysis-1",
      [
        suggestion("kept"),
        suggestion("gone"),
        suggestion("req-kept"),
        suggestion("req-gone"),
        suggestion("failed"),
        suggestion("done"),
      ],
      [notFound(suggestion("failed"))]
    )
      .recordResolutionRequest({ suggestionId: "req-kept", action: "accept" })
      .recordResolutionRequest({ suggestionId: "req-gone", action: "reject" })
      .recordResolution({ suggestionId: "done", action: "accept", result: { status: "accepted" } });

    const { ledger: reconciled, changed } = ledger.reconcile(new Set(["kept", "req-kept"]));

    expect(changed).toBe(true);
    expect(
      Object.fromEntries(reconciled.entries.map((entry) => [entry.suggestion.id, entry.review]))
    ).toEqual({
      kept: { kind: "pending" },
      gone: { kind: "closed", status: "resolved-outside-stylistic" },
      "req-kept": { kind: "pending" },
      "req-gone": { kind: "resolved", action: "reject" },
      failed: {
        kind: "apply-failed",
        reason: "not-found",
        message: "anchor no encontrado",
        stage: "context",
      },
      done: { kind: "resolved", action: "accept" },
    });
  });

  it("reports no change and returns the same ledger when Word agrees", () => {
    const ledger = record(ReviewLedger.empty(), "analysis-1", [suggestion("s1")]);

    const result = ledger.reconcile(new Set(["s1"]));

    expect(result.changed).toBe(false);
    expect(result.ledger).toBe(ledger);
  });
});

describe("ReviewLedger snapshots", () => {
  it("round-trips through a snapshot", () => {
    const ledger = record(ReviewLedger.empty(), "analysis-1", [
      suggestion("s1"),
    ]).recordResolutionRequest({
      suggestionId: "s1",
      action: "accept",
    });

    expect(ReviewLedger.fromSnapshot(ledger.toSnapshot()).toSnapshot()).toEqual(
      ledger.toSnapshot()
    );
  });

  it("knows whether any suggestion still waits for the author", () => {
    const ledger = record(ReviewLedger.empty(), "analysis-1", [suggestion("s1"), suggestion("s2")]);

    expect(ledger.hasPendingSuggestions()).toBe(true);
    expect(
      ledger
        .recordResolution({ suggestionId: "s1", action: "accept", result: { status: "accepted" } })
        .recordResolution({ suggestionId: "s2", action: "reject", result: { status: "rejected" } })
        .hasPendingSuggestions()
    ).toBe(false);
  });

  it("starts empty", () => {
    expect(ReviewLedger.empty().toSnapshot()).toEqual({
      schemaVersion: REVIEW_LEDGER_SCHEMA_VERSION,
      entries: [],
    });
    expect(ReviewLedger.empty().isEmpty()).toBe(true);
  });
});

describe("ReviewLedger.discard and reinstate", () => {
  function ledgerWithFailures(): ReviewLedger {
    const [a, b, c, d] = ["a", "b", "c", "d"].map((id) => suggestion(id));
    return record(ReviewLedger.empty(), "analysis-1", [a, b, c, d], [notFound(b), notFound(d)]);
  }

  it("removes the discarded not-applied entries and returns them with their position", () => {
    const ledger = ledgerWithFailures();

    const { ledger: next, discarded } = ledger.discard(["b", "d"]);

    expect(next.entries.map((entry) => entry.suggestion.id)).toEqual(["a", "c"]);
    expect(discarded.map(({ index, entry }) => `${index}:${entry.suggestion.id}`)).toEqual([
      "1:b",
      "3:d",
    ]);
  });

  it("never discards an entry that is not an apply failure", () => {
    const ledger = ledgerWithFailures();

    const { ledger: next, discarded } = ledger.discard(["a", "c", "missing"]);

    expect(next).toBe(ledger);
    expect(discarded).toEqual([]);
  });

  it("reinstates discarded entries unchanged and in their original order", () => {
    const ledger = ledgerWithFailures();
    const { ledger: next, discarded } = ledger.discard(["b", "d"]);

    const restored = next.reinstate(discarded);

    expect(restored.toSnapshot()).toEqual(ledger.toSnapshot());
  });

  it("skips a discarded entry whose suggestion is already in the ledger", () => {
    const ledger = ledgerWithFailures();
    const { ledger: next, discarded } = ledger.discard(["b"]);
    const again = next.reinstate(discarded);

    expect(again.reinstate(discarded)).toBe(again);
  });
});
