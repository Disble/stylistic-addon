/**
 * First hub version whose analysis request accepts `title`. An older hub
 * refuses a request that carries it, so the title is sent only from here on.
 * Pending the hub's release of the field; change it when the hub confirms it.
 */
export const HUB_ANALYSIS_TITLE_MIN_VERSION = "1.3.0";

/** Longest title the hub accepts. */
export const HUB_ANALYSIS_TITLE_MAX_LENGTH = 255;

/** A release version (`1.2.1`) with an optional pre-release (`1.3.0-beta.1`). */
export const HUB_VERSION_PATTERN = /^(\d+)\.(\d+)\.(\d+)(-[\w.]+)?$/;
