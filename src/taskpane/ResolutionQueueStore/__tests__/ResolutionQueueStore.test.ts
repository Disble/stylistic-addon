import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { enqueueWordTask, whenWordTasksIdle } from "../ResolutionQueueStore";
import { WORD_SLOW_NOTICE_MS, useResolutionQueueStore } from "../ResolutionQueueStore.constants";

/** Creates a promise a test can hold open and release on demand, to keep a queued job running. */
function hold(): { promise: Promise<void>; release: () => void } {
  let release!: () => void;
  const promise = new Promise<void>((resolve) => {
    release = resolve;
  });
  return { promise, release };
}

/** Reads whether the queue currently reports a slow Word job. */
function isWordSlow(): boolean {
  return useResolutionQueueStore.getState().isWordSlow;
}

describe("resolution queue slow-Word notice", () => {
  beforeEach(() => {
    vi.useFakeTimers();
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(async () => {
    vi.useRealTimers();
    vi.restoreAllMocks();
    await whenWordTasksIdle();
  });

  it("shows the notice only once a job runs past the threshold, and clears it when the job ends", async () => {
    const job = hold();
    const run = enqueueWordTask(() => job.promise);

    await vi.advanceTimersByTimeAsync(WORD_SLOW_NOTICE_MS - 1);
    expect(isWordSlow()).toBe(false);

    await vi.advanceTimersByTimeAsync(1);
    expect(isWordSlow()).toBe(true);
    expect(console.warn).toHaveBeenCalledOnce();

    job.release();
    await run;
    expect(isWordSlow()).toBe(false);
  });

  it("never starts the next job before a slow one ends, however long it runs", async () => {
    const slow = hold();
    const order: string[] = [];
    const first = enqueueWordTask(async () => {
      await slow.promise;
      order.push("first");
    });
    const second = enqueueWordTask(async () => {
      order.push("second");
    });

    await vi.advanceTimersByTimeAsync(WORD_SLOW_NOTICE_MS * 6);
    expect(order).toEqual([]);

    slow.release();
    await Promise.all([first, second]);
    expect(order).toEqual(["first", "second"]);
  });

  it("clears the notice when a slow job fails, and still runs the next job", async () => {
    let fail!: (error: Error) => void;
    const failing = enqueueWordTask(
      () =>
        new Promise<void>((_resolve, reject) => {
          fail = reject;
        })
    );
    const next = vi.fn(async () => undefined);
    const nextRun = enqueueWordTask(next);

    await vi.advanceTimersByTimeAsync(WORD_SLOW_NOTICE_MS);
    expect(isWordSlow()).toBe(true);

    fail(new Error("Word failed"));
    await expect(failing).rejects.toThrow("Word failed");
    await nextRun;
    expect(isWordSlow()).toBe(false);
    expect(next).toHaveBeenCalledOnce();
  });

  it("does not show the notice for a job that ends before the threshold", async () => {
    await enqueueWordTask(async () => undefined);
    await vi.advanceTimersByTimeAsync(WORD_SLOW_NOTICE_MS * 2);

    expect(isWordSlow()).toBe(false);
    expect(console.warn).not.toHaveBeenCalled();
  });
});
