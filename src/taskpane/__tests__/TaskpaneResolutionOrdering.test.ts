import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { SuggestionResolutionMediatorResult } from "../../domain/suggestion/SuggestionResolutionWorkflow";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import {
  acceptResultsPanelSuggestion,
  resetResultsPanelState,
  setResultsPanelData,
  whenResultsPanelResolutionsIdle,
} from "../ResultsPanelStore";
import { handleCleanup, handleDisableTrackChanges } from "../TaskpaneBootstrap";
import type { TaskpaneBootstrapRuntime } from "../TaskpaneBootstrap";
import { handleAnalyze, handleRetryAnalysisQuery } from "../TaskpaneAnalysisHandlers";
import {
  clearTaskpaneAsyncAnalysisSession,
  setTaskpaneAsyncAnalysisSnapshot,
} from "../TaskpaneAsyncAnalysisSession";
import type { TaskpaneAnalysisHandlersRuntime } from "../TaskpaneAnalysisHandlers";
import { resetTaskpaneShellState } from "../TaskpaneShellStore";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Mediator result of a suggestion accepted in a pending review. */
const ACCEPTED = {
  status: "accepted",
  taskpaneState: {
    documentState: "pending-review",
    showDisableTrackChangesCta: false,
    showCleanupSection: false,
  },
} as unknown as SuggestionResolutionMediatorResult;

/** Seeds one card and clicks Accept; Word "answers" only when `release` is called. */
function clickAcceptAndHold(): { release: () => void; events: string[] } {
  const events: string[] = [];
  let release!: () => void;
  const answer = new Promise<SuggestionResolutionMediatorResult>((resolve) => {
    release = () => {
      events.push("resolution-certified");
      resolve(ACCEPTED);
    };
  });
  const deps: ResultsPanelDeps = {
    navigateToText: vi.fn(),
    discardSuggestions: vi.fn().mockResolvedValue([]),
    reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
    acceptSuggestion: vi.fn().mockReturnValue(answer),
    rejectSuggestion: vi.fn(),
  };
  setResultsPanelData(
    [makeSuggestion({ id: "s-1" })],
    {
      successCount: 1,
      failedSuggestions: [],
      pendingAfter: {
        pendingStylisticArtifacts: 1,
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
  void acceptResultsPanelSuggestion("s-1");
  return { release, events };
}

/** Lets queued timers and microtasks run before the next assertion. */
function flush(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

describe("Word actions wait for queued resolutions", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(async () => {
    await whenResultsPanelResolutionsIdle();
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  it("runs the comment cleanup only after the queued resolution is certified", async () => {
    const { release, events } = clickAcceptAndHold();
    const runtime = {
      documentPort: {
        cleanupResolvedComments: vi.fn(async () => {
          events.push("cleanup");
          return { deleted: 0, kept: 0 };
        }),
      },
    } as unknown as TaskpaneBootstrapRuntime;

    const cleanup = handleCleanup(runtime);
    await flush();
    expect(events).toEqual([]);

    release();
    await cleanup;
    expect(events).toEqual(["resolution-certified", "cleanup"]);
  });

  it("disables Track Changes only after the queued resolution is certified", async () => {
    const { release, events } = clickAcceptAndHold();
    const runtime = {
      reviewSessionMediator: {
        disableTrackChanges: vi.fn(async () => {
          events.push("disable-track-changes");
          return { showDisableTrackChangesCta: false };
        }),
      },
    } as unknown as TaskpaneBootstrapRuntime;

    const disabling = handleDisableTrackChanges(runtime);
    await flush();
    expect(events).toEqual([]);

    release();
    await disabling;
    expect(events).toEqual(["resolution-certified", "disable-track-changes"]);
  });

  it("starts a new analysis only after the queued resolution is certified", async () => {
    const { release, events } = clickAcceptAndHold();
    const runtime = {
      stateMachine: {
        isRunning: false,
        transition: vi.fn(() => {
          events.push("analysis-started");
          throw new Error("stop the pipeline here");
        }),
      },
      cancelState: { value: false },
      getSelectedGenero: () => "narrativa",
    } as unknown as TaskpaneAnalysisHandlersRuntime;

    const analysis = handleAnalyze(runtime).catch(() => undefined);
    await flush();
    expect(events).toEqual([]);

    release();
    await analysis;
    expect(events).toEqual(["resolution-certified", "analysis-started"]);
  });

  it("lets a Cancel during the queue wait stop the analysis that follows", async () => {
    const { release } = clickAcceptAndHold();
    let canceledAtStart: boolean | undefined;
    const runtime = {
      stateMachine: { isRunning: false, transition: vi.fn(), reset: vi.fn() },
      cancelState: { value: false },
      getSelectedGenero: () => "narrativa",
      refreshCleanupVisibility: vi.fn(),
      orchestrator: {
        run: vi.fn(async (ctx: { shouldCancelAnalysis: () => boolean }) => {
          canceledAtStart = ctx.shouldCancelAnalysis();
        }),
      },
    } as unknown as TaskpaneAnalysisHandlersRuntime;

    const analysis = handleAnalyze(runtime);
    await flush();
    runtime.cancelState.value = true;
    release();
    await analysis;

    expect(canceledAtStart).toBe(true);
  });

  it("ignores a second retry click while the first one waits for the queue", async () => {
    const { release } = clickAcceptAndHold();
    setTaskpaneAsyncAnalysisSnapshot({
      isSelection: false,
      activeAnalysisId: null,
      retryableAnalysisId: "a-1",
    });
    const getAnalysis = vi.fn(async () => {
      throw new Error("offline");
    });
    const runtime = {
      analysisPort: { getAnalysis },
      cancelState: { value: false },
    } as unknown as TaskpaneAnalysisHandlersRuntime;

    const first = handleRetryAnalysisQuery(runtime);
    const second = handleRetryAnalysisQuery(runtime);
    release();
    await Promise.all([first, second]);

    expect(getAnalysis).toHaveBeenCalledOnce();
    clearTaskpaneAsyncAnalysisSession();
  });
});
