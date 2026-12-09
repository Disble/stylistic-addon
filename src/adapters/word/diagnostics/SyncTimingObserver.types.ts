/** One host round-trip inside a measurement window. */
export interface SyncTimingEntry {
  /** Start, in ms since the window opened. */
  at: number;
  /** Duration of the round-trip in ms. */
  ms: number;
  /** Shortened call site; a leading `!` marks a sync that rejected. */
  site: string;
}

/** One card action plus the host activity that follows it. */
export interface SyncTimingWindow {
  action: string;
  suggestionId: string;
  startedAt: number;
  entries: SyncTimingEntry[];
  baselineMs?: number;
  actionMs?: number;
  actionEndAt?: number;
  outcome?: "ok" | "threw";
}

/** Compact result handed to the diagnostics sink. */
export interface SyncTimingReport {
  suggestionId: string;
  /** One-line summary, at most 500 characters. */
  message: string;
  /** One row per sync (`at+ms site`), at most 4000 characters. */
  details: string;
}

/** Shape of `ClientRequestContext.prototype.sync` as the probe wraps it. */
export type SyncFunction = (this: unknown, ...args: unknown[]) => PromiseLike<unknown>;
