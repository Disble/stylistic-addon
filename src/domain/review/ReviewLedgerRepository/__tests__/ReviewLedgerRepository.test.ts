import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { ReviewLedger } from "../../ReviewLedger";
import { ReviewLedgerRepository } from "../ReviewLedgerRepository";
import type { IPendingArtifactsPort, IReviewLedgerPort } from "../../../ports";
import type { ReviewLedgerLoadResult, ReviewLedgerSnapshot } from "../../ReviewLedger";
import type { Suggestion } from "../../../suggestion/Suggestion.types";

/** Builds a suggestion fixture, overridable per test. */
function suggestion(id: string): Suggestion {
  return {
    id,
    context: `contexto ${id}`,
    anchor: "de",
    suggestedText: "a",
    justification: "j",
    category: "c",
    severity: "low",
    type: "track-change",
  };
}

/** Builds a recorded analysis fixture holding one suggestion per id. */
function analysis(analysisId: string, ids: string[]) {
  return {
    analysisId,
    isSelection: false,
    recordedAt: "2026-12-09T10:00:00.000Z",
    suggestions: ids.map(suggestion),
    failures: [],
  };
}

/** Builds the snapshot of a ledger that already holds the given suggestion ids. */
function storedLedger(ids: string[]): ReviewLedgerSnapshot {
  return ReviewLedger.empty().recordAnalysis(analysis("stored", ids)).toSnapshot();
}

/** In-memory ledger port that records saves and can delay or fail them. */
class FakeLedgerPort implements IReviewLedgerPort {
  saved: ReviewLedgerSnapshot[] = [];
  cleared = 0;
  saveDelays: number[] = [];
  failNextSave = false;

  constructor(public stored: ReviewLedgerLoadResult = { status: "absent" }) {}

  load = vi.fn(async () => this.stored);

  async save(snapshot: ReviewLedgerSnapshot): Promise<void> {
    const delay = this.saveDelays.shift() ?? 0;
    await new Promise((resolve) => setTimeout(resolve, delay));
    if (this.failNextSave) {
      this.failNextSave = false;
      throw new Error("host busy");
    }
    this.saved.push(snapshot);
    this.stored = { status: "loaded", snapshot };
  }

  async clear(): Promise<void> {
    this.cleared += 1;
    this.stored = { status: "absent" };
  }
}

/** Builds a pending-artifacts port that reports the given suggestion ids. */
const artifacts = (ids: string[]): IPendingArtifactsPort => ({
  getPendingSuggestionIds: vi.fn(async () => new Set(ids)),
});

/** Lists the saved snapshots as `id:review-kind` pairs. */
const savedIds = (port: FakeLedgerPort) =>
  port.saved.map((snapshot) =>
    snapshot.entries.map((entry) => `${entry.suggestion.id}:${entry.review.kind}`)
  );

describe("ReviewLedgerRepository", () => {
  beforeEach(() => {
    vi.spyOn(console, "warn").mockImplementation(() => {});
    vi.spyOn(console, "error").mockImplementation(() => {});
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("restores the stored ledger reconciled with Word and writes it back only when it changed", async () => {
    const port = new FakeLedgerPort({ status: "loaded", snapshot: storedLedger(["kept", "gone"]) });
    const repository = new ReviewLedgerRepository(port, artifacts(["kept"]));

    const restored = await repository.restore();

    expect(restored.status).toBe("restored");
    expect(
      restored.status === "restored" && restored.ledger.entries.map((entry) => entry.review.kind)
    ).toEqual(["pending", "closed"]);
    expect(savedIds(port)).toEqual([["kept:pending", "gone:closed"]]);
  });

  it("does not write when nothing is stored", async () => {
    const port = new FakeLedgerPort();
    const repository = new ReviewLedgerRepository(port, artifacts([]));

    const restored = await repository.restore();

    expect(restored.status === "restored" && restored.ledger.isEmpty()).toBe(true);
    expect(port.saved).toEqual([]);
  });

  it("builds on the stored ledger even when an analysis is recorded before restore", async () => {
    const port = new FakeLedgerPort({ status: "loaded", snapshot: storedLedger(["old"]) });
    const repository = new ReviewLedgerRepository(port, artifacts(["old", "new"]));

    await repository.recordAnalysis(analysis("analysis-2", ["new"]));

    expect(savedIds(port)).toEqual([["old:pending", "new:pending"]]);
    expect(port.load).toHaveBeenCalledTimes(1);
  });

  it("resolves recordAnalysis with the resulting ledger, carried-over entries included", async () => {
    const port = new FakeLedgerPort({ status: "loaded", snapshot: storedLedger(["old"]) });
    const repository = new ReviewLedgerRepository(port, artifacts(["old", "new"]));

    const ledger = await repository.recordAnalysis(analysis("analysis-2", ["new"]));

    expect(ledger?.entries.map((entry) => `${entry.suggestion.id}:${entry.analysisId}`)).toEqual([
      "old:stored",
      "new:analysis-2",
    ]);
  });

  it("resolves recordAnalysis with null and writes nothing when the stored ledger is blocked", async () => {
    const port = new FakeLedgerPort({ status: "unsupported", schemaVersion: 9 });
    const repository = new ReviewLedgerRepository(port, artifacts([]));

    const ledger = await repository.recordAnalysis(analysis("analysis-2", ["new"]));

    expect(ledger).toBeNull();
    expect(port.saved).toEqual([]);
  });

  it("applies writes one at a time, in call order, even when a save is slow", async () => {
    const port = new FakeLedgerPort();
    port.saveDelays = [30, 0, 0];
    const repository = new ReviewLedgerRepository(port, artifacts([]));

    await Promise.all([
      repository.recordAnalysis(analysis("analysis-1", ["s1"])),
      repository.recordResolutionRequest({ suggestionId: "s1", action: "accept" }),
      repository.recordResolution({
        suggestionId: "s1",
        action: "accept",
        result: { status: "accepted" },
      }),
    ]);

    expect(savedIds(port)).toEqual([["s1:pending"], ["s1:resolution-requested"], ["s1:resolved"]]);
  });

  it.each([
    [{ status: "unsupported", schemaVersion: 9 } as const],
    [{ status: "unreadable", reason: "bad json" } as const],
  ])("never overwrites a stored ledger it cannot understand (%o)", async (stored) => {
    const port = new FakeLedgerPort(stored);
    const repository = new ReviewLedgerRepository(port, artifacts([]));

    await expect(repository.restore()).resolves.toEqual({
      status: "unavailable",
      reason: stored.status,
    });
    await repository.recordAnalysis(analysis("analysis-1", ["s1"]));
    await repository.recordResolutionRequest({ suggestionId: "s1", action: "accept" });
    await repository.recordResolution({
      suggestionId: "s1",
      action: "accept",
      result: { status: "accepted" },
    });

    expect(port.saved).toEqual([]);
  });

  it("skips the operation when the ledger cannot be read from Word, and reads it again next time", async () => {
    const port = new FakeLedgerPort({ status: "loaded", snapshot: storedLedger(["old"]) });
    port.load.mockRejectedValueOnce(new Error("host error"));
    const repository = new ReviewLedgerRepository(port, artifacts(["old", "s1"]));

    await expect(repository.restore()).resolves.toEqual({
      status: "unavailable",
      reason: "load-failed",
    });
    expect(port.saved).toEqual([]);
    await repository.recordAnalysis(analysis("analysis-1", ["s1"]));

    expect(port.load).toHaveBeenCalledTimes(2);
    expect(savedIds(port)).toEqual([["old:pending", "s1:pending"]]);
  });

  it("reports reconcile-failed and writes nothing when Word's pending artifacts cannot be read", async () => {
    const port = new FakeLedgerPort({ status: "loaded", snapshot: storedLedger(["s1"]) });
    const repository = new ReviewLedgerRepository(port, {
      getPendingSuggestionIds: vi.fn(async () => {
        throw new Error("host error");
      }),
    });

    await expect(repository.restore()).resolves.toEqual({
      status: "unavailable",
      reason: "reconcile-failed",
    });
    expect(port.saved).toEqual([]);
  });

  it("never lets an unexpected failure reach the review workflow, and keeps working after it", async () => {
    const malformed = { status: "loaded", snapshot: storedLedger(["s1"]) } as const;
    const port = new FakeLedgerPort({
      ...malformed,
      snapshot: {
        ...malformed.snapshot,
        entries: malformed.snapshot.entries.map(({ review: _review, ...entry }) => entry),
      } as unknown as ReviewLedgerSnapshot,
    });
    const repository = new ReviewLedgerRepository(port, artifacts(["s1"]));

    await expect(repository.restore()).resolves.toEqual({
      status: "unavailable",
      reason: "reconcile-failed",
    });
    await expect(repository.hasPendingSuggestions()).resolves.toBe(false);
    await expect(
      repository.recordResolution({ suggestionId: "s1", action: "accept" } as never)
    ).resolves.toBeUndefined();
    await expect(
      repository.recordAnalysis({
        ...analysis("analysis-2", ["s2"]),
        failures: [{} as never],
      })
    ).resolves.toBeNull();
    expect(port.saved).toEqual([]);

    await repository.clear();
    await repository.recordAnalysis(analysis("analysis-3", ["s3"]));
    expect(savedIds(port)).toEqual([["s3:pending"]]);
  });

  it("keeps recording after a failed save", async () => {
    const port = new FakeLedgerPort();
    port.failNextSave = true;
    const repository = new ReviewLedgerRepository(port, artifacts([]));

    await repository.recordAnalysis(analysis("analysis-1", ["s1"]));
    await repository.recordResolution({
      suggestionId: "s1",
      action: "reject",
      result: { status: "rejected" },
    });

    expect(savedIds(port)).toEqual([["s1:resolved"]]);
  });

  it("clears the stored ledger, including one it could not understand, and starts over", async () => {
    const port = new FakeLedgerPort({ status: "unsupported", schemaVersion: 9 });
    const repository = new ReviewLedgerRepository(port, artifacts([]));
    await repository.restore();

    await repository.clear();
    await repository.recordAnalysis(analysis("analysis-1", ["s1"]));

    expect(port.cleared).toBe(1);
    expect(savedIds(port)).toEqual([["s1:pending"]]);
  });

  it("keeps the stored ledger when it could not be removed", async () => {
    const port = new FakeLedgerPort({ status: "loaded", snapshot: storedLedger(["old"]) });
    port.clear = vi.fn(async () => {
      throw new Error("host busy");
    });
    const repository = new ReviewLedgerRepository(port, artifacts(["old", "s1"]));

    await expect(repository.clear()).resolves.toBe(false);
    await repository.recordAnalysis(analysis("analysis-1", ["s1"]));

    expect(savedIds(port)).toEqual([["old:pending", "s1:pending"]]);
  });

  it("tells whether suggestions still wait for the author", async () => {
    const port = new FakeLedgerPort({ status: "loaded", snapshot: storedLedger(["s1"]) });
    const repository = new ReviewLedgerRepository(port, artifacts(["s1"]));

    await expect(repository.hasPendingSuggestions()).resolves.toBe(true);
    await repository.recordResolution({
      suggestionId: "s1",
      action: "accept",
      result: { status: "accepted" },
    });
    await expect(repository.hasPendingSuggestions()).resolves.toBe(false);
  });
});

describe("ReviewLedgerRepository discard", () => {
  beforeEach(() => {
    vi.spyOn(console, "warn").mockImplementation(() => {});
    vi.spyOn(console, "error").mockImplementation(() => {});
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  function failedAnalysis(analysisId: string, ids: string[], failedIds: string[]) {
    const base = analysis(analysisId, ids);
    return {
      ...base,
      failures: failedIds.map((id) => ({
        suggestion: suggestion(id),
        reason: "not-found" as const,
        message: "anchor no encontrado",
      })),
    };
  }

  it("persists the ledger without the discarded entries, so they do not return on reopen", async () => {
    const port = new FakeLedgerPort();
    const repository = new ReviewLedgerRepository(port, artifacts(["a", "c"]));
    await repository.recordAnalysis(failedAnalysis("analysis-1", ["a", "b", "c"], ["b"]));

    const discarded = await repository.discard(["b"]);

    expect(discarded.map(({ entry }) => entry.suggestion.id)).toEqual(["b"]);
    expect(savedIds(port)[savedIds(port).length - 1]).toEqual(["a:pending", "c:pending"]);

    const reopened = new ReviewLedgerRepository(port, artifacts(["a", "c"]));
    const restored = await reopened.restore();
    expect(
      restored.status === "restored" && restored.ledger.entries.map((e) => e.suggestion.id)
    ).toEqual(["a", "c"]);
  });

  it("reinstates the same entries unchanged when the author undoes the discard", async () => {
    const port = new FakeLedgerPort();
    const repository = new ReviewLedgerRepository(port, artifacts(["a", "c"]));
    await repository.recordAnalysis(failedAnalysis("analysis-1", ["a", "b", "c"], ["b"]));
    const before = port.saved[port.saved.length - 1];

    const discarded = await repository.discard(["b"]);
    await repository.reinstate(discarded);

    expect(port.saved[port.saved.length - 1]).toEqual(before);
  });

  it("writes nothing when nothing was discardable", async () => {
    const port = new FakeLedgerPort();
    const repository = new ReviewLedgerRepository(port, artifacts(["a"]));
    await repository.recordAnalysis(analysis("analysis-1", ["a"]));
    const writes = port.saved.length;

    const discarded = await repository.discard(["a", "missing"]);
    await repository.reinstate(discarded);

    expect(discarded).toEqual([]);
    expect(port.saved).toHaveLength(writes);
  });

  it("resolves with nothing and writes nothing when the stored ledger is blocked", async () => {
    const port = new FakeLedgerPort({ status: "unsupported", schemaVersion: 9 });
    const repository = new ReviewLedgerRepository(port, artifacts([]));

    expect(await repository.discard(["b"])).toEqual([]);
    expect(port.saved).toEqual([]);
  });
});
