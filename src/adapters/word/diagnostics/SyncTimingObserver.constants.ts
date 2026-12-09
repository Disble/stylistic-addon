/** Quiet period after the click that still belongs to the same window (navigation, refresh). */
export const SYNC_TIMING_SETTLE_MS = 4000;

/** Hub limits: `message` 500 characters, `observedText` 4000. */
export const SYNC_TIMING_MESSAGE_MAX = 500;
export const SYNC_TIMING_DETAILS_MAX = 3900;

/** Raw stack frames kept per sync; the probe's own frames are stripped later as a shared prefix. */
export const SYNC_TIMING_FRAMES_KEPT = 6;
