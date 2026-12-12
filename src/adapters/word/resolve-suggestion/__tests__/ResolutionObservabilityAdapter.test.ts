import { afterEach, describe, expect, it, vi } from "vitest";
import { ResolutionObservabilityReporter } from "../ResolutionObservabilityAdapter";
import { makeObservabilityPortSpy } from "./ResolveSuggestionWorkflowTestHelper";

describe("ResolutionObservabilityReporter.mergeMetadata", () => {
  const reporter = new ResolutionObservabilityReporter("s-1", "accept", makeObservabilityPortSpy());

  it("returns an empty object when neither side has metadata", () => {
    expect(reporter.mergeMetadata()).toEqual({});
  });

  it("returns the only side that is present", () => {
    const base = { reason: "base" };
    const extra = { reason: "extra" };

    expect(reporter.mergeMetadata(undefined, extra)).toBe(extra);
    expect(reporter.mergeMetadata(base)).toBe(base);
  });

  it("lets the extra metadata win over the base on conflicting keys", () => {
    expect(
      reporter.mergeMetadata({ reason: "base", attempted: 1 }, { reason: "extra", completed: 2 })
    ).toEqual({ reason: "extra", attempted: 1, completed: 2 });
  });
});

describe("ResolutionObservabilityReporter events and snapshots", () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("emits a phase event correlated with the workflow attempt id", async () => {
    const port = makeObservabilityPortSpy();
    const reporter = new ResolutionObservabilityReporter("s-1", "reject", port);
    reporter.setWorkflowAttemptId("s-1:reject:1");

    await reporter.emitPhase("execute", "started", { attempted: 2 });

    expect(port.emitEvent).toHaveBeenCalledWith({
      workflowAttemptId: "s-1:reject:1",
      suggestionId: "s-1",
      action: "reject",
      phase: "execute",
      outcome: "started",
      metadata: { attempted: 2 },
    });
  });

  it("degrades an Error from the port into a warning instead of failing the workflow", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => undefined);
    const reporter = new ResolutionObservabilityReporter(
      "s-1",
      "accept",
      makeObservabilityPortSpy(new Error("port down"))
    );

    await expect(reporter.emitPhase("locate", "failed")).resolves.toBeUndefined();

    expect(warn).toHaveBeenCalledWith(expect.stringContaining('suggestionId="s-1" phase=locate'));
    expect(warn).toHaveBeenCalledWith(expect.stringContaining("port down"));
  });

  it("degrades a non-Error rejection from the port into a warning with its text", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => undefined);
    const reporter = new ResolutionObservabilityReporter(
      "s-1",
      "accept",
      makeObservabilityPortSpy("string failure")
    );

    await reporter.emitPhase("locate", "failed");

    expect(warn).toHaveBeenCalledWith(expect.stringContaining("string failure"));
  });

  it("captures a snapshot with the optional evidence only when provided", async () => {
    const port = makeObservabilityPortSpy();
    const reporter = new ResolutionObservabilityReporter("s-2", "accept", port);
    reporter.setWorkflowAttemptId("attempt-2");
    const hostEvidence = { trackedChangeCount: 2 };
    const heuristicDiagnostics = { note: "heuristic" };

    await reporter.captureSnapshot("after-execute-before-cleanup", { phase: "pending" });
    await reporter.captureSnapshot(
      "after-cleanup-before-return",
      { phase: "resolved" },
      hostEvidence,
      heuristicDiagnostics
    );

    const calls = vi.mocked(port.captureSnapshot).mock.calls.map(([snapshot]) => snapshot);
    expect(calls[0]).toEqual({
      workflowAttemptId: "attempt-2",
      suggestionId: "s-2",
      action: "accept",
      label: "after-execute-before-cleanup",
      workflowState: { phase: "pending" },
    });
    expect(calls[1]).toMatchObject({
      label: "after-cleanup-before-return",
      hostEvidence,
      heuristicDiagnostics,
    });
  });

  it("degrades snapshot failures into warnings for both Error and non-Error rejections", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => undefined);
    const withError = new ResolutionObservabilityReporter(
      "s-3",
      "accept",
      makeObservabilityPortSpy(new Error("snapshot down"))
    );
    const withText = new ResolutionObservabilityReporter(
      "s-3",
      "accept",
      makeObservabilityPortSpy("snapshot text")
    );

    await withError.captureSnapshot("after-execute-before-cleanup", { phase: "pending" });
    await withText.captureSnapshot("after-execute-before-cleanup", { phase: "pending" });

    expect(warn).toHaveBeenCalledWith(expect.stringContaining("snapshot down"));
    expect(warn).toHaveBeenCalledWith(expect.stringContaining("snapshot text"));
  });
});
