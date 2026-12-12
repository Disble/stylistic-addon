import { describe, expect, it, vi } from "vitest";
import type { Suggestion } from "../../../../domain/suggestion/Suggestion.types";
import { DocumentReviewStateInspector } from "../DocumentReviewStateInspector";
import type { ResolutionObservation } from "../ResolutionContext";
import { ResolutionErrorSerializer } from "../ResolutionErrorParser";
import { ResolutionObservabilityReporter } from "../ResolutionObservabilityAdapter";
import { ResolveSuggestionResultFactory } from "../ResolveSuggestionResultFactory";
import { ResolveSuggestionTrackChangeOrchestrator } from "../ResolveSuggestionTrackChangeOrchestrator";
import type { SuggestionLocator } from "../SuggestionLocator";
import type { SuggestionResolutionCleanup } from "../SuggestionResolutionCleanup";
import type { SuggestionResolutionObserver } from "../SuggestionResolutionObserver";
import {
  makeObservabilityPortSpy,
  makeReviewState,
  makeWorkflowSuggestion,
} from "./ResolveSuggestionWorkflowTestHelper";

/** What the fake environment of one scenario does. */
type ScenarioOptions = {
  suggestion?: Suggestion;
  locateStatus?: string;
  withSelectedCc?: boolean;
  observation?: Partial<ResolutionObservation>;
  metadataCleanup?: () => Promise<unknown>;
  preview?: unknown;
};

/** Builds the orchestrator over real factory, reporter and serializer with fake host collaborators. */
function makeScenario(options: ScenarioOptions = {}) {
  const pendingBefore = makeReviewState(1);
  const pendingAfter = makeReviewState(0);
  const selectedCc = {} as Word.ContentControl;
  const selectedComment = { comment: {} as Word.Comment, range: {} as Word.Range };
  const collection = {
    items: [{} as Word.TrackedChange],
    load: vi.fn(),
    acceptAll: vi.fn(),
    rejectAll: vi.fn(),
  };
  const observation: ResolutionObservation = {
    selectedCc,
    selectedComment,
    trackedChanges: collection.items,
    trackedChangesCollection: collection,
    observationStatus: "confirmed-pending",
    ...options.observation,
  };
  const port = makeObservabilityPortSpy();
  const stateInspector = Object.assign(new DocumentReviewStateInspector(), {
    inspect: vi.fn(async () => pendingBefore),
    inspectAfterResolution: vi.fn(async () => pendingAfter),
  });
  const locator = {
    locateResolutionArtifacts: vi.fn(async () => ({
      candidates: [selectedCc],
      selectedCc: options.withSelectedCc === false ? null : selectedCc,
      locateStatus: options.locateStatus ?? "confirmed-pending",
    })),
  } as unknown as SuggestionLocator;
  const observer = {
    observeResolutionCandidates: vi.fn(async () => observation),
  } as unknown as SuggestionResolutionObserver;
  const cleanup = {
    deleteResolvedTrackChangeMetadata:
      options.metadataCleanup ??
      vi.fn(async () => ({ deletedContentControls: [], failedContentControls: [] })),
    previewCleanupExcludingComment: vi.fn(async () => options.preview),
    deleteLocatedStylisticCommentAfterResolution: vi.fn(async () => true),
  } as unknown as SuggestionResolutionCleanup;
  const orchestrator = new ResolveSuggestionTrackChangeOrchestrator(
    options.suggestion ?? makeWorkflowSuggestion(),
    "accept",
    locator,
    cleanup,
    observer,
    new ResolveSuggestionResultFactory("accept", stateInspector),
    stateInspector,
    new ResolutionObservabilityReporter("s-workflow", "accept", port),
    new ResolutionErrorSerializer()
  );
  return { orchestrator, observer, cleanup, collection, port, pendingBefore, pendingAfter };
}

/** Builds a request context whose sync resolves. */
function makeSyncingContext(): Word.RequestContext {
  return { sync: vi.fn(async () => undefined) } as unknown as Word.RequestContext;
}

/** Lists the phase and outcome pairs the observability port received. */
function emittedPhases(port: ReturnType<typeof makeObservabilityPortSpy>): string[] {
  return vi.mocked(port.emitEvent).mock.calls.map(([event]) => `${event.phase}:${event.outcome}`);
}

describe("ResolveSuggestionTrackChangeOrchestrator before any mutation", () => {
  it.each(["ambiguous-location", "identity-lost"] as const)(
    "fails closed as %s without observing or mutating",
    async (locateStatus) => {
      const scenario = makeScenario({ locateStatus, withSelectedCc: false });

      const outcome = await scenario.orchestrator.execute({} as Word.RequestContext);

      expect(outcome.status).toBe(locateStatus);
      expect(outcome.trackedChangesAffected).toBe(0);
      expect(outcome.error).toBeTruthy();
      expect(scenario.observer.observeResolutionCandidates).not.toHaveBeenCalled();
      expect(scenario.collection.acceptAll).not.toHaveBeenCalled();
    }
  );

  it("reports cc-not-found when no wrapper was selected", async () => {
    const scenario = makeScenario({ locateStatus: "cc-not-found", withSelectedCc: false });

    const outcome = await scenario.orchestrator.execute({} as Word.RequestContext);

    expect(outcome.status).toBe("cc-not-found");
    expect(outcome.pendingAfter).toBe(scenario.pendingBefore);
    expect(scenario.observer.observeResolutionCandidates).not.toHaveBeenCalled();
  });

  it.each([
    ["a blank anchor", makeWorkflowSuggestion({ anchor: "   " })],
    ["a comment-only suggestion", makeWorkflowSuggestion({ type: "comment-only" })],
  ])("rejects %s as an invalid track-change contract", async (_label, suggestion) => {
    const scenario = makeScenario({ suggestion });

    const outcome = await scenario.orchestrator.execute({} as Word.RequestContext);

    expect(outcome.status).toBe("error");
    expect(outcome.error).toContain("Contrato invalido de track-change");
    expect(scenario.observer.observeResolutionCandidates).not.toHaveBeenCalled();
    expect(scenario.collection.acceptAll).not.toHaveBeenCalled();
  });

  it("degrades an unobservable wrapper to a warning and never mutates", async () => {
    const scenario = makeScenario({
      observation: { observationStatus: "unobservable", trackedChanges: [] },
    });

    const outcome = await scenario.orchestrator.execute({} as Word.RequestContext);

    expect(outcome.status).toBe("unobservable");
    expect(emittedPhases(scenario.port)).toContain("observe-before:warning");
    expect(scenario.collection.acceptAll).not.toHaveBeenCalled();
  });

  it("keeps an explicit mixed-group observation and reports it as failed", async () => {
    const scenario = makeScenario({ observation: { observationStatus: "mixed-group" } });

    const outcome = await scenario.orchestrator.execute({} as Word.RequestContext);

    expect(outcome.status).toBe("mixed-group");
    expect(emittedPhases(scenario.port)).toContain("observe-before:failed");
  });

  it("normalizes a non-actionable observation status to unobservable", async () => {
    const scenario = makeScenario({ observation: { observationStatus: "confirmed-resolved" } });

    const outcome = await scenario.orchestrator.execute({} as Word.RequestContext);

    expect(outcome.status).toBe("unobservable");
    expect(scenario.collection.acceptAll).not.toHaveBeenCalled();
  });
});

describe("ResolveSuggestionTrackChangeOrchestrator after observation", () => {
  it("reports an execute error and keeps the comment when the wrapper has no collection", async () => {
    const scenario = makeScenario({ observation: { trackedChangesCollection: undefined } });

    const outcome = await scenario.orchestrator.execute(makeSyncingContext());

    expect(outcome.status).toBe("error");
    expect(outcome.error).toContain("colección operacional");
    expect(scenario.cleanup.deleteLocatedStylisticCommentAfterResolution).not.toHaveBeenCalled();
  });

  it("turns a throwing metadata cleanup into a cleanup-metadata error and still deletes the comment", async () => {
    const scenario = makeScenario({
      metadataCleanup: vi.fn(async () => {
        throw "metadata kaboom";
      }),
    });

    const outcome = await scenario.orchestrator.execute(makeSyncingContext());

    expect(outcome.status).toBe("error");
    expect(outcome.error).toBe("metadata kaboom");
    expect(emittedPhases(scenario.port)).toContain("cleanup-metadata:failed");
    expect(scenario.cleanup.previewCleanupExcludingComment).not.toHaveBeenCalled();
    expect(scenario.cleanup.deleteLocatedStylisticCommentAfterResolution).toHaveBeenCalledOnce();
  });

  it("omits the cleanup preview from the outcome when the host preview failed", async () => {
    const scenario = makeScenario({ preview: undefined });

    const outcome = await scenario.orchestrator.execute(makeSyncingContext());

    expect(outcome.status).toBe("accepted");
    expect(outcome.commentDeleted).toBe(true);
    expect("cleanupPreview" in outcome).toBe(false);
  });
});
