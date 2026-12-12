import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import type { Suggestion } from "../../../suggestion/Suggestion.types";
import type { SuggestionResolutionMediatorResult } from "../../../suggestion/SuggestionResolutionWorkflow";
import { ReviewLedgerRecordingResolver } from "../ReviewLedgerRecordingResolver";
import type { ResolutionLedger } from "../ReviewLedgerRecordingResolver.types";

/** Builds a suggestion fixture, overridable per test. */
const suggestion: Suggestion = {
  id: "s-1",
  context: "contexto",
  anchor: "de",
  suggestedText: "a",
  justification: "j",
  category: "c",
  severity: "low",
  type: "track-change",
};

/** Builds the mediator result of a resolution, overridable per test. */
function makeResult(
  overrides: Partial<SuggestionResolutionMediatorResult> = {}
): SuggestionResolutionMediatorResult {
  return {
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
    ...overrides,
  };
}

/** Builds a ledger spy that records the order of its calls. */
function makeLedger() {
  const calls: string[] = [];
  const ledger = {
    recordResolutionRequest: vi.fn(async (request) => {
      calls.push(`request:${request.action}`);
    }),
    recordResolution: vi.fn(async (resolution) => {
      calls.push(`outcome:${resolution.result.status}`);
    }),
  } satisfies ResolutionLedger;
  return { ledger, calls };
}

describe("ReviewLedgerRecordingResolver", () => {
  beforeEach(() => {
    vi.spyOn(console, "error").mockImplementation(() => {});
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("records the request (without the author's comment) before Word is asked and the outcome after, returning the inner result unchanged", async () => {
    const { ledger, calls } = makeLedger();
    const result = makeResult({ status: "rejected" });
    const inner = {
      acceptSuggestion: vi.fn(),
      rejectSuggestion: vi.fn(async () => {
        calls.push("word");
        return result;
      }),
    };
    const resolver = new ReviewLedgerRecordingResolver(inner, ledger);

    const returned = await resolver.rejectSuggestion(suggestion, "demasiado largo");

    expect(returned).toBe(result);
    expect(inner.rejectSuggestion).toHaveBeenCalledWith(suggestion, "demasiado largo");
    expect(ledger.recordResolutionRequest).toHaveBeenCalledWith({
      suggestionId: "s-1",
      action: "reject",
    });
    expect(ledger.recordResolution).toHaveBeenCalledWith({
      suggestionId: "s-1",
      action: "reject",
      result: { status: "rejected" },
    });
    expect(calls).toEqual(["request:reject", "word", "outcome:rejected"]);
  });

  it("does not wait for the request write before asking Word", async () => {
    const { ledger } = makeLedger();
    ledger.recordResolutionRequest.mockReturnValue(new Promise(() => {}));
    const inner = {
      acceptSuggestion: vi.fn(async () => makeResult()),
      rejectSuggestion: vi.fn(),
    };

    const returned = await new ReviewLedgerRecordingResolver(inner, ledger).acceptSuggestion(
      suggestion
    );

    expect(returned.status).toBe("accepted");
    expect(ledger.recordResolutionRequest).toHaveBeenCalledWith({
      suggestionId: "s-1",
      action: "accept",
    });
  });

  it("passes the error phase of a failed resolution to the ledger", async () => {
    const { ledger } = makeLedger();
    const inner = {
      acceptSuggestion: vi.fn(async () =>
        makeResult({ status: "error", errorPhase: "cleanup-metadata" })
      ),
      rejectSuggestion: vi.fn(),
    };

    await new ReviewLedgerRecordingResolver(inner, ledger).acceptSuggestion(suggestion);

    expect(ledger.recordResolution).toHaveBeenCalledWith({
      suggestionId: "s-1",
      action: "accept",
      result: { status: "error", errorPhase: "cleanup-metadata" },
    });
  });

  it("records an error outcome and rethrows when the inner call throws", async () => {
    const { ledger } = makeLedger();
    const failure = new Error("Word closed");
    const inner = {
      acceptSuggestion: vi.fn(async () => {
        throw failure;
      }),
      rejectSuggestion: vi.fn(),
    };

    await expect(
      new ReviewLedgerRecordingResolver(inner, ledger).acceptSuggestion(suggestion)
    ).rejects.toBe(failure);

    expect(ledger.recordResolution).toHaveBeenCalledWith({
      suggestionId: "s-1",
      action: "accept",
      result: { status: "error" },
    });
  });

  it("never lets a ledger failure change or block the resolution result", async () => {
    const { ledger } = makeLedger();
    ledger.recordResolutionRequest.mockRejectedValue(new Error("disk full"));
    ledger.recordResolution.mockImplementation(() => {
      throw new Error("sync failure");
    });
    const result = makeResult();
    const inner = {
      acceptSuggestion: vi.fn(async () => result),
      rejectSuggestion: vi.fn(),
    };

    const returned = await new ReviewLedgerRecordingResolver(inner, ledger).acceptSuggestion(
      suggestion
    );

    expect(returned).toBe(result);
  });
});
