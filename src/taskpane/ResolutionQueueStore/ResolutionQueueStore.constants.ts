import { create } from "zustand";
import type { ResolutionQueueState, WordQueueTail } from "./ResolutionQueueStore.types";

/** How long one queued Word job may run before the results panel says Word is still working. */
export const WORD_SLOW_NOTICE_MS = 10_000;

/** Zustand store exposing the serial Word queue's slow-job notice to React. */
export const useResolutionQueueStore = create<ResolutionQueueState>()(() => ({
  isWordSlow: false,
}));

/** Tail of the serial Word queue: the next job starts once this promise settles. */
export const WORD_QUEUE_TAIL: WordQueueTail = { promise: Promise.resolve() };
