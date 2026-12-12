/* global console */
import { afterEach, describe, expect, it, vi } from "vitest";
import type {
  ResolutionObservabilityEvent,
  ResolutionObservabilitySnapshot,
} from "../../../domain/suggestion/SuggestionResolutionWorkflow";
import { ConsoleResolutionObservabilityAdapter } from "../ConsoleResolutionObservabilityAdapter";
import { NoopResolutionObservabilityAdapter } from "../NoopResolutionObservabilityAdapter";

/** Phase event used by both adapters. */
const EVENT: ResolutionObservabilityEvent = {
  workflowAttemptId: "attempt-1",
  suggestionId: "s-1",
  action: "accept",
  phase: "execute",
  outcome: "started",
};

/** Snapshot used by both adapters. */
const SNAPSHOT: ResolutionObservabilitySnapshot = {
  workflowAttemptId: "attempt-1",
  suggestionId: "s-1",
  action: "reject",
  label: "after-execute-before-cleanup",
  workflowState: { step: 1 },
};

afterEach(() => {
  vi.restoreAllMocks();
});

describe("ConsoleResolutionObservabilityAdapter", () => {
  it("writes the event to the console without throwing", async () => {
    const log = vi.spyOn(console, "log").mockImplementation(() => {});

    await expect(new ConsoleResolutionObservabilityAdapter().emitEvent(EVENT)).resolves.toBe(
      undefined
    );

    expect(log).toHaveBeenCalledWith("📡 [ResolutionEvent]", EVENT);
  });

  it("writes the snapshot to the console without throwing", async () => {
    const log = vi.spyOn(console, "log").mockImplementation(() => {});

    await expect(
      new ConsoleResolutionObservabilityAdapter().captureSnapshot(SNAPSHOT)
    ).resolves.toBe(undefined);

    expect(log).toHaveBeenCalledWith("🧪 [ResolutionSnapshot]", SNAPSHOT);
  });
});

describe("NoopResolutionObservabilityAdapter", () => {
  it("ignores events and snapshots silently", async () => {
    const log = vi.spyOn(console, "log").mockImplementation(() => {});
    const adapter = new NoopResolutionObservabilityAdapter();

    await expect(adapter.emitEvent(EVENT)).resolves.toBe(undefined);
    await expect(adapter.captureSnapshot(SNAPSHOT)).resolves.toBe(undefined);

    expect(log).not.toHaveBeenCalled();
  });
});
