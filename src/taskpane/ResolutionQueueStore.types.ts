/** Reactive state of the serial Word queue. */
export type ResolutionQueueState = Readonly<{
  /** True while the running job has taken longer than `WORD_SLOW_NOTICE_MS`. */
  isWordSlow: boolean;
}>;
