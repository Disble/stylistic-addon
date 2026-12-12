import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { SuggestionResolutionMediatorResult } from "../../domain/suggestion/SuggestionResolutionWorkflow";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import {
  acceptResultsPanelSuggestion,
  getResultsPanelState,
  rejectResultsPanelSuggestion,
  resetResultsPanelState,
  setResultsPanelData,
  setResultsPanelFeedbackComment,
  whenResultsPanelResolutionsIdle,
} from "../ResultsPanelStore";
import { computeResultsPanelChipCounts } from "../ResultsPanelFilters";
import { getTaskpaneShellState, resetTaskpaneShellState } from "../TaskpaneShellStore";
import { ResultSuggestionCard } from "../components/ResultSuggestionCard";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Builds a mediator result for an accepted suggestion, letting a test override any field. */
function result(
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
    documentState: "ready-to-disable-track-changes",
    feedbackStatus: "sent",
    taskpaneState: {
      documentState: "ready-to-disable-track-changes",
      showDisableTrackChangesCta: true,
      showCleanupSection: false,
    },
    ...overrides,
  };
}

/** A promise a test settles by hand, to hold a resolution in flight. */
type Deferred = {
  promise: Promise<SuggestionResolutionMediatorResult>;
  resolve: (value: SuggestionResolutionMediatorResult) => void;
  reject: (error: Error) => void;
};

/** Creates a deferred mediator result that the test resolves or rejects later. */
function deferred(): Deferred {
  let resolve!: Deferred["resolve"];
  let reject!: Deferred["reject"];
  const promise = new Promise<SuggestionResolutionMediatorResult>((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

/** Fills the panel with applied suggestions so a test can resolve them. */
function seed(deps: ResultsPanelDeps, ids: string[] = ["s-1"]): void {
  setResultsPanelData(
    ids.map((id) => makeSuggestion({ id })),
    {
      successCount: ids.length,
      failedSuggestions: [],
      pendingAfter: {
        pendingStylisticArtifacts: ids.length,
        hasPendingStylisticArtifacts: true,
        trackChangesActive: true,
      },
      documentState: "pending-review",
      trackChangesActivatedForBatch: true,
      pendingComments: [],
    },
    [],
    false,
    deps
  );
}

/** Returns the card of a suggestion, failing the test when the panel does not hold it. */
function card(id: string) {
  const found = getResultsPanelState().cards.find((entry) => entry.suggestion.id === id);
  if (!found) throw new Error(`missing card ${id}`);
  return found;
}

/** Renders the markup of one card of the panel. */
function renderCard(id: string): string {
  return renderToStaticMarkup(
    React.createElement(ResultSuggestionCard, {
      card: card(id),
      onAccept: async () => {},
      onDiscard: () => {},
      onFeedbackCommentChange: () => {},
      onNavigate: async () => {},
      onReject: async () => {},
      onToggleFeedback: () => {},
    })
  );
}

describe("optimistic suggestion resolution", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(async () => {
    await whenResultsPanelResolutionsIdle();
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  it("moves the card to the processed group at once, confirming, without changing its state or counts", async () => {
    const pending = deferred();
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn().mockReturnValue(pending.promise),
      rejectSuggestion: vi.fn(),
    };
    seed(deps, ["s-1", "s-2"]);
    const summaryBefore = getResultsPanelState().summaryText;

    const done = acceptResultsPanelSuggestion("s-1");

    expect(card("s-1").cardGroup).toBe("processed");
    expect(card("s-1").hideActions).toBe(true);
    expect(card("s-1").isResolving).toBe(true);
    expect(card("s-1").state).toBe("pending");
    expect(getResultsPanelState().cards.map((entry) => entry.suggestion.id)).toEqual([
      "s-2",
      "s-1",
    ]);
    expect(getResultsPanelState().summaryText).toBe(summaryBefore);
    expect(getTaskpaneShellState().disableTrackChangesCtaVisible).toBe(false);
    expect(renderCard("s-1")).toContain("Confirmando en Word");

    pending.resolve(result());
    await done;

    expect(card("s-1").state).toBe("accepted");
    expect(card("s-1").isResolving).toBe(false);
    expect(card("s-1").cardGroup).toBe("processed");
    expect(getTaskpaneShellState().disableTrackChangesCtaVisible).toBe(true);
    expect(renderCard("s-1")).not.toContain("Confirmando en Word");
  });

  it("sends the card back to the pending group with its actions and a note when Word does not confirm", async () => {
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi
        .fn()
        .mockResolvedValue(
          result({ status: "unobservable", feedbackStatus: "skipped", error: "sin evidencia" })
        ),
      rejectSuggestion: vi.fn(),
    };
    seed(deps, ["s-1", "s-2"]);

    await acceptResultsPanelSuggestion("s-1");

    expect(card("s-1").cardGroup).toBe("active");
    expect(card("s-1").hideActions).toBe(false);
    expect(card("s-1").isResolving).toBe(false);
    expect(card("s-1").resolutionNote).toBe("(Word no confirmó la resolución; reintentá)");
    expect(getResultsPanelState().cards[0].suggestion.id).toBe("s-1");
    expect(getTaskpaneShellState().status.message).toBe("sin evidencia");
  });

  it("sends the card back with a note when the resolution throws", async () => {
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn(),
      rejectSuggestion: vi.fn().mockRejectedValue(new Error("Word falló")),
    };
    seed(deps);

    await rejectResultsPanelSuggestion("s-1");

    expect(card("s-1").cardGroup).toBe("active");
    expect(card("s-1").hideActions).toBe(false);
    expect(card("s-1").state).toBe("error");
    expect(card("s-1").resolutionNote).toBe("(no se pudo resolver; reintentá)");
    expect(getTaskpaneShellState().status.message).toBe("Word falló");
  });

  it("resolves queued cards one at a time, in click order", async () => {
    const first = deferred();
    const calls: string[] = [];
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn((suggestion) => {
        calls.push(`accept:${suggestion.id}`);
        return first.promise;
      }),
      rejectSuggestion: vi.fn((suggestion) => {
        calls.push(`reject:${suggestion.id}`);
        return Promise.resolve(result({ status: "rejected" }));
      }),
    };
    seed(deps, ["s-1", "s-2"]);

    const one = acceptResultsPanelSuggestion("s-1");
    const two = rejectResultsPanelSuggestion("s-2");
    await Promise.resolve();
    await Promise.resolve();

    expect(calls).toEqual(["accept:s-1"]);
    expect(card("s-2").cardGroup).toBe("processed");
    expect(card("s-2").isResolving).toBe(true);

    first.resolve(result());
    await Promise.all([one, two]);

    expect(calls).toEqual(["accept:s-1", "reject:s-2"]);
    expect(card("s-1").state).toBe("accepted");
    expect(card("s-2").state).toBe("rejected");
  });

  it("ignores a second click on a card that is already queued", async () => {
    const pending = deferred();
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn().mockReturnValue(pending.promise),
      rejectSuggestion: vi.fn(),
    };
    seed(deps);

    const first = acceptResultsPanelSuggestion("s-1");
    await rejectResultsPanelSuggestion("s-1");
    await acceptResultsPanelSuggestion("s-1");
    pending.resolve(result());
    await first;

    expect(deps.acceptSuggestion).toHaveBeenCalledTimes(1);
    expect(deps.rejectSuggestion).not.toHaveBeenCalled();
  });

  it("captures the feedback comment at click time", async () => {
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn().mockResolvedValue(result()),
      rejectSuggestion: vi.fn(),
    };
    seed(deps);
    setResultsPanelFeedbackComment("s-1", "  buena  ");

    const done = acceptResultsPanelSuggestion("s-1");
    setResultsPanelFeedbackComment("s-1", "cambiado después");
    await done;

    expect(deps.acceptSuggestion).toHaveBeenCalledWith(card("s-1").suggestion, "buena");
  });

  it("reports idle only after every queued resolution settled", async () => {
    const pending = deferred();
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn().mockReturnValue(pending.promise),
      rejectSuggestion: vi.fn(),
    };
    seed(deps);
    let idle = false;

    void acceptResultsPanelSuggestion("s-1");
    const waiting = whenResultsPanelResolutionsIdle().then(() => {
      idle = true;
    });
    await Promise.resolve();
    expect(idle).toBe(false);

    pending.resolve(result());
    await waiting;
    expect(idle).toBe(true);
    expect(card("s-1").state).toBe("accepted");
  });

  it("keeps a confirming card in its severity chip until Word certifies it", async () => {
    const pending = deferred();
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn().mockReturnValue(pending.promise),
      rejectSuggestion: vi.fn(),
    };
    seed(deps, ["s-1", "s-2"]);
    const before = computeResultsPanelChipCounts(getResultsPanelState().cards);

    const done = acceptResultsPanelSuggestion("s-1");
    expect(computeResultsPanelChipCounts(getResultsPanelState().cards)).toEqual(before);

    pending.resolve(result());
    await done;
    const after = computeResultsPanelChipCounts(getResultsPanelState().cards);
    expect(after.accepted).toBe(before.accepted + 1);
    expect(after.failed).toBe(before.failed);
  });

  it("does not apply a late result to a results panel that was replaced meanwhile", async () => {
    const pending = deferred();
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn().mockReturnValue(pending.promise),
      rejectSuggestion: vi.fn(),
    };
    seed(deps, ["s-1"]);

    const done = acceptResultsPanelSuggestion("s-1");
    seed(deps, ["s-1"]);
    const summaryBefore = getResultsPanelState().summaryText;
    pending.resolve(result());
    await done;

    expect(card("s-1").state).toBe("pending");
    expect(card("s-1").cardGroup).toBe("active");
    expect(card("s-1").hideActions).toBe(false);
    expect(getResultsPanelState().summaryText).toBe(summaryBefore);
    expect(getTaskpaneShellState().disableTrackChangesCtaVisible).toBe(false);
  });
  it("skips the Word call of a queued click whose results panel was replaced before its turn", async () => {
    const first = deferred();
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi.fn().mockReturnValueOnce(first.promise).mockResolvedValue(result()),
      rejectSuggestion: vi.fn(),
    };
    seed(deps, ["s-1", "s-2"]);

    const firstDone = acceptResultsPanelSuggestion("s-1");
    const secondDone = acceptResultsPanelSuggestion("s-2");
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(deps.acceptSuggestion).toHaveBeenCalledOnce();
    seed(deps, ["s-3"]);
    first.resolve(result());
    await Promise.all([firstDone, secondDone]);

    expect(deps.acceptSuggestion).toHaveBeenCalledOnce();
    expect(card("s-3").state).toBe("pending");
  });

  it("returns a card before its nearest click-time follower still in its group when the next one was queued too", async () => {
    const first = deferred();
    const second = deferred();
    const deps: ResultsPanelDeps = {
      navigateToText: vi.fn(),
      discardSuggestions: vi.fn().mockResolvedValue([]),
      reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
      acceptSuggestion: vi
        .fn()
        .mockReturnValueOnce(first.promise)
        .mockReturnValueOnce(second.promise),
      rejectSuggestion: vi.fn(),
    };
    seed(deps, ["s-1", "s-2", "s-3"]);

    const firstDone = acceptResultsPanelSuggestion("s-1");
    const secondDone = acceptResultsPanelSuggestion("s-2");
    first.resolve(result({ status: "unobservable", feedbackStatus: "skipped" }));
    await firstDone;

    expect(getResultsPanelState().cards.map((entry) => entry.suggestion.id)).toEqual([
      "s-1",
      "s-3",
      "s-2",
    ]);
    second.resolve(result());
    await secondDone;
  });
});
