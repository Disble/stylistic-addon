import { describe, expect, it, vi } from "vitest";
import { REVIEW_MEMORY_INITIAL_STATE } from "../ReviewMemorySection.constants";
import {
  confirmReviewMemoryClear,
  requestReviewMemoryClear,
  reviewMemoryReducer,
} from "../ReviewMemorySection.helpers";
import type {
  ReviewMemorySectionAction,
  ReviewMemorySectionState,
} from "../ReviewMemorySection.types";

/** Runs the flow functions against the real reducer, recording each state. */
function createFlow(onHasPending: () => Promise<boolean>, onClear: () => Promise<boolean>) {
  let state: ReviewMemorySectionState = REVIEW_MEMORY_INITIAL_STATE;
  const states: ReviewMemorySectionState[] = [];
  const dispatch = (action: ReviewMemorySectionAction) => {
    state = reviewMemoryReducer(state, action);
    states.push(state);
  };
  return { deps: { onHasPending, onClear }, dispatch, states, current: () => state };
}

describe("review memory flow", () => {
  it("opens the confirmation with the pending warning only when suggestions are pending", async () => {
    const pending = createFlow(vi.fn().mockResolvedValue(true), vi.fn());
    await requestReviewMemoryClear(pending.deps, pending.dispatch);
    expect(pending.states.map((s) => s.step)).toEqual(["checking", "confirming"]);
    expect(pending.current().hasPending).toBe(true);

    const none = createFlow(vi.fn().mockResolvedValue(false), vi.fn());
    await requestReviewMemoryClear(none.deps, none.dispatch);
    expect(none.current()).toMatchObject({ step: "confirming", hasPending: false });
  });

  it("does not remove anything just by asking", async () => {
    const onClear = vi.fn();
    const flow = createFlow(vi.fn().mockResolvedValue(true), onClear);

    await requestReviewMemoryClear(flow.deps, flow.dispatch);

    expect(onClear).not.toHaveBeenCalled();
  });

  it("keeps the warning when the pending check fails", async () => {
    const flow = createFlow(vi.fn().mockRejectedValue(new Error("boom")), vi.fn());

    await requestReviewMemoryClear(flow.deps, flow.dispatch);

    expect(flow.current()).toMatchObject({ step: "confirming", hasPending: true });
  });

  it("cancelling returns to idle without clearing", async () => {
    const onClear = vi.fn();
    const flow = createFlow(vi.fn().mockResolvedValue(true), onClear);
    await requestReviewMemoryClear(flow.deps, flow.dispatch);

    flow.dispatch({ type: "cancelled" });

    expect(flow.current()).toEqual(REVIEW_MEMORY_INITIAL_STATE);
    expect(onClear).not.toHaveBeenCalled();
  });

  it("confirming clears once and reports success", async () => {
    const onClear = vi.fn().mockResolvedValue(true);
    const flow = createFlow(vi.fn().mockResolvedValue(true), onClear);
    await requestReviewMemoryClear(flow.deps, flow.dispatch);

    await confirmReviewMemoryClear(flow.deps, flow.dispatch);

    expect(onClear).toHaveBeenCalledOnce();
    expect(flow.states.map((s) => s.step).slice(-2)).toEqual(["clearing", "idle"]);
    expect(flow.current().outcome).toBe("success");
  });

  it("reports failure when clear returns false or throws", async () => {
    const refused = createFlow(vi.fn(), vi.fn().mockResolvedValue(false));
    await confirmReviewMemoryClear(refused.deps, refused.dispatch);
    expect(refused.current()).toMatchObject({ step: "idle", outcome: "failure" });

    const thrown = createFlow(vi.fn(), vi.fn().mockRejectedValue(new Error("boom")));
    await confirmReviewMemoryClear(thrown.deps, thrown.dispatch);
    expect(thrown.current()).toMatchObject({ step: "idle", outcome: "failure" });
  });

  it("starting again clears the previous message", async () => {
    const flow = createFlow(vi.fn().mockResolvedValue(false), vi.fn().mockResolvedValue(true));
    await confirmReviewMemoryClear(flow.deps, flow.dispatch);
    expect(flow.current().outcome).toBe("success");

    await requestReviewMemoryClear(flow.deps, flow.dispatch);

    expect(flow.current().outcome).toBe("none");
  });
});
