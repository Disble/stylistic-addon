/** Reactive state of the serial Word queue. */
export type ResolutionQueueState = Readonly<{
  /** True while the running job has taken longer than `WORD_SLOW_NOTICE_MS`. */
  isWordSlow: boolean;
}>;

/** Mutable holder for the promise that the next queued Word job waits on. */
export type WordQueueTail = {
  /** Settles when the most recently queued job has finished. */
  promise: Promise<void>;
};
