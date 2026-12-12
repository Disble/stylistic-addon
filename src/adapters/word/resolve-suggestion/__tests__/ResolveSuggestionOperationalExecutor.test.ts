import { describe, expect, it, vi } from "vitest";
import type { ResolutionObservation } from "../ResolutionContext";
import { ResolutionErrorSerializer } from "../ResolutionErrorParser";
import { ResolutionObservabilityReporter } from "../ResolutionObservabilityAdapter";
import { ResolveSuggestionOperationalExecutor } from "../ResolveSuggestionOperationalExecutor";
import { makeObservabilityPortSpy } from "./ResolveSuggestionWorkflowTestHelper";

/** Builds an observation whose collection is made of spies, or no collection at all. */
function makeObservation(withCollection: boolean) {
  const collection = {
    items: [{}, {}] as Word.TrackedChange[],
    load: vi.fn(),
    acceptAll: vi.fn(),
    rejectAll: vi.fn(),
  };
  const observation: ResolutionObservation = {
    selectedCc: {} as Word.ContentControl,
    selectedComment: null,
    trackedChanges: collection.items,
    ...(withCollection ? { trackedChangesCollection: collection } : {}),
    observationStatus: "confirmed-pending",
  };
  return { observation, collection };
}

/** Wires the executor to a real reporter over a spy port and a context that syncs. */
function makeExecutor(action: "accept" | "reject", syncImpl?: () => Promise<void>) {
  const port = makeObservabilityPortSpy();
  const executor = new ResolveSuggestionOperationalExecutor(
    action,
    new ResolutionObservabilityReporter("s-exec", action, port),
    new ResolutionErrorSerializer()
  );
  const context = {
    sync: vi.fn(syncImpl ?? (async () => undefined)),
  } as unknown as Word.RequestContext;
  return { executor, context, port };
}

/** Lists the phase and outcome pairs the port received, in order. */
function emittedPhases(port: ReturnType<typeof makeObservabilityPortSpy>): string[] {
  return vi.mocked(port.emitEvent).mock.calls.map(([event]) => `${event.phase}:${event.outcome}`);
}

describe("ResolveSuggestionOperationalExecutor", () => {
  it("fails closed without touching the host when the wrapper exposes no collection", async () => {
    const { executor, context, port } = makeExecutor("accept");
    const { observation } = makeObservation(false);

    const report = await executor.execute(context, observation);

    expect(report).toEqual({
      attempted: 0,
      completed: 0,
      remaining: 0,
      error: "La sugerencia no expuso una colección operacional ejecutable dentro del wrapper.",
    });
    expect(context.sync).not.toHaveBeenCalled();
    expect(port.emitEvent).not.toHaveBeenCalled();
  });

  it("accepts the whole collection and reports every change as completed", async () => {
    const { executor, context, port } = makeExecutor("accept");
    const { observation, collection } = makeObservation(true);

    const report = await executor.execute(context, observation);

    expect(collection.acceptAll).toHaveBeenCalledOnce();
    expect(collection.rejectAll).not.toHaveBeenCalled();
    expect(report).toEqual({ attempted: 2, completed: 2, remaining: 0 });
    expect(emittedPhases(port)).toEqual(["execute:started", "execute:succeeded"]);
  });

  it("rejects the whole collection when the action is reject", async () => {
    const { executor, context } = makeExecutor("reject");
    const { observation, collection } = makeObservation(true);

    const report = await executor.execute(context, observation);

    expect(collection.rejectAll).toHaveBeenCalledOnce();
    expect(collection.acceptAll).not.toHaveBeenCalled();
    expect(report.completed).toBe(2);
  });

  it("reports the host failure with nothing completed and emits a failed phase", async () => {
    const { executor, context, port } = makeExecutor("accept", async () => {
      throw new Error("sync exploded");
    });
    const { observation } = makeObservation(true);

    const report = await executor.execute(context, observation);

    expect(report).toEqual({
      attempted: 2,
      completed: 0,
      remaining: 2,
      failureIndex: 0,
      error: "sync exploded",
    });
    expect(emittedPhases(port)).toEqual(["execute:started", "execute:failed"]);
  });
});
