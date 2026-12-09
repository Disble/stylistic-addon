import { create } from "zustand";
import { WORD_SLOW_NOTICE_MS } from "./ResolutionQueueStore.constants";
import type { ResolutionQueueState } from "./ResolutionQueueStore.types";

/** Zustand store exposing the serial Word queue's slow-job notice to React. */
export const useResolutionQueueStore = create<ResolutionQueueState>()(() => ({
  isWordSlow: false,
}));

let queueTail: Promise<void> = Promise.resolve();

/**
 * Runs Word jobs strictly one at a time, in the order they were queued.
 *
 * There is deliberately no timeout that releases the queue: an Office.js batch
 * is not transactional and may still finish in Word after a timeout, so starting
 * the next job early would break click order and could act on a half-done state.
 * A job that runs too long shows a notice instead, and the notice clears when
 * the job ends.
 */
export function enqueueWordTask(job: () => Promise<void>): Promise<void> {
  const run = queueTail.then(() => runWatched(job));
  queueTail = run.catch(() => undefined);
  return run;
}

/** Resolves once every queued job has settled, including jobs queued while waiting. */
export async function whenWordTasksIdle(): Promise<void> {
  const tail = queueTail;
  await tail;
  if (tail !== queueTail) {
    await whenWordTasksIdle();
  }
}

async function runWatched(job: () => Promise<void>): Promise<void> {
  const notice = setTimeout(() => {
    console.warn(
      `⚠️ [Taskpane] a queued Word action has run for over ${WORD_SLOW_NOTICE_MS / 1000} s; later actions wait for it`
    );
    useResolutionQueueStore.setState({ isWordSlow: true });
  }, WORD_SLOW_NOTICE_MS);

  try {
    await job();
  } finally {
    clearTimeout(notice);
    useResolutionQueueStore.setState({ isWordSlow: false });
  }
}
