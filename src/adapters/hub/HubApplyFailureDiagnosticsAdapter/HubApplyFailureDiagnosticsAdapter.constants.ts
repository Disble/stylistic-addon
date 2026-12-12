/** Hub route that logs suggestions the add-in could not locate. */
export const APPLY_FAILURES_ROUTE = "/diagnostics/apply-failures";

/** Hub contract limit (characters) for the failure message. */
export const APPLY_FAILURE_MESSAGE_MAX_LENGTH = 500;
/** Hub contract limit (characters) for each label field. */
export const APPLY_FAILURE_LABEL_MAX_LENGTH = 64;

/** Hub contract limit for `appliedBefore`; the most recent ids are kept. */
export const APPLY_FAILURE_APPLIED_BEFORE_MAX_COUNT = 200;

/** Placeholder for a required label the add-in could not read. */
export const APPLY_FAILURE_UNKNOWN_LABEL = "unknown";
