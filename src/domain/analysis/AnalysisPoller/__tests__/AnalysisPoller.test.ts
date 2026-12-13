import { describe, expect, it, vi } from "vitest";
import type { IAnalysisPort } from "../../../ports";
import type { AnalysisSnapshot, AnalysisStatus } from "../../Analysis.types";
import { AnalysisPoller } from "../AnalysisPoller";

/** Builds an analysis snapshot with the given status. */
function snapshot(status: AnalysisStatus): AnalysisSnapshot {
  return { analysisId: "a-1", status, chunks: [], progress: null, profile: "unchanged" };
}

/** Builds a port whose `getAnalysis` is the given stub. */
function portWith(getAnalysis: IAnalysisPort["getAnalysis"]): IAnalysisPort {
  return { getAnalysis } as unknown as IAnalysisPort;
}

describe("AnalysisPoller.waitUntilFinished", () => {
  it("returns a terminal snapshot without reading the port", async () => {
    const getAnalysis = vi.fn();
    const done = snapshot("completed");

    const outcome = await new AnalysisPoller(portWith(getAnalysis), 0).waitUntilFinished(done);

    expect(outcome).toEqual({ kind: "finished", snapshot: done });
    expect(getAnalysis).not.toHaveBeenCalled();
  });

  it("polls until the analysis leaves running and reports every read", async () => {
    const getAnalysis = vi
      .fn()
      .mockResolvedValueOnce(snapshot("running"))
      .mockResolvedValueOnce(snapshot("completed"));
    const onPoll = vi.fn();

    const outcome = await new AnalysisPoller(portWith(getAnalysis), 0).waitUntilFinished(
      snapshot("running"),
      { onPoll }
    );

    expect(outcome).toEqual({ kind: "finished", snapshot: snapshot("completed") });
    expect(getAnalysis).toHaveBeenCalledWith("a-1");
    expect(onPoll).toHaveBeenCalledTimes(2);
  });

  it("stops without reading when the caller canceled", async () => {
    const getAnalysis = vi.fn();

    const outcome = await new AnalysisPoller(portWith(getAnalysis), 0).waitUntilFinished(
      snapshot("running"),
      { shouldCancel: () => true }
    );

    expect(outcome).toEqual({ kind: "canceled-locally" });
    expect(getAnalysis).not.toHaveBeenCalled();
  });

  it("reports a failed read with the trimmed error message", async () => {
    const getAnalysis = vi.fn().mockRejectedValue(new Error("  offline "));

    const outcome = await new AnalysisPoller(portWith(getAnalysis), 0).waitUntilFinished(
      snapshot("running")
    );

    expect(outcome).toEqual({ kind: "poll-failed", message: "offline" });
  });

  it("reports an unknown error when the thrown value has no message", async () => {
    const getAnalysis = vi.fn().mockRejectedValue("nope");

    const outcome = await new AnalysisPoller(portWith(getAnalysis), 0).waitUntilFinished(
      snapshot("running")
    );

    expect(outcome).toEqual({ kind: "poll-failed", message: "error desconocido" });
  });
});
