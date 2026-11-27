/** Hub route that logs suggestions the add-in could not locate. */
export const LOCATE_FAILURES_ROUTE = "/diagnostics/locate-failures";

/** Hub contract limits (characters) for the locate-failure body. */
export const LOCATE_FAILURE_MESSAGE_MAX_LENGTH = 500;
export const LOCATE_FAILURE_OBSERVED_TEXT_MAX_LENGTH = 4000;
export const LOCATE_FAILURE_LABEL_MAX_LENGTH = 64;

/** Placeholder for a required label the add-in could not read. */
export const LOCATE_FAILURE_UNKNOWN_LABEL = "unknown";
