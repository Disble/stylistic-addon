import { WORD_SLOW_NOTICE_MS, useResolutionQueueStore } from "./ResolutionQueueStore.constants";

/**
 * Runs one Word job and shows the slow-job notice when it runs longer than the threshold.
 * @param job The Word job to run.
 * @returns A promise that settles with the job; the notice is cleared when the job ends.
 */
export async function runWatched(job: () => Promise<void>): Promise<void> {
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
