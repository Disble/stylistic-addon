/**
 * Passes of an analysis, in the order the hub runs them. The values are the
 * hub's pipeline step ids.
 */
export const ANALYSIS_PASSES = ["static-check", "instructions", "correction"] as const;
