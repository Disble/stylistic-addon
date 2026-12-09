import { REVIEW_MEMORY_INITIAL_STATE } from "./ReviewMemorySection.constants";
import type {
  ReviewMemoryDispatch,
  ReviewMemoryFlowDeps,
  ReviewMemorySectionAction,
  ReviewMemorySectionState,
} from "./ReviewMemorySection.types";

/** Pure transitions of the clearing flow. */
export function reviewMemoryReducer(
  state: ReviewMemorySectionState,
  action: ReviewMemorySectionAction
): ReviewMemorySectionState {
  switch (action.type) {
    case "check-started":
      return { step: "checking", hasPending: false, outcome: "none" };
    case "confirmation-requested":
      return { step: "confirming", hasPending: action.hasPending, outcome: "none" };
    case "cancelled":
      return REVIEW_MEMORY_INITIAL_STATE;
    case "clear-started":
      return { ...state, step: "clearing" };
    case "clear-finished":
      return {
        step: "idle",
        hasPending: false,
        outcome: action.cleared ? "success" : "failure",
      };
  }
}

/**
 * Asks whether suggestions are still pending, then opens the confirmation.
 * A failed check is treated as "pending" so the warning is never skipped.
 */
export async function requestReviewMemoryClear(
  deps: ReviewMemoryFlowDeps,
  dispatch: ReviewMemoryDispatch
): Promise<void> {
  dispatch({ type: "check-started" });
  let hasPending = true;
  try {
    hasPending = await deps.onHasPending();
  } catch {
    hasPending = true;
  }
  dispatch({ type: "confirmation-requested", hasPending });
}

/** Removes the review memory and reports the outcome; a throw counts as failure. */
export async function confirmReviewMemoryClear(
  deps: ReviewMemoryFlowDeps,
  dispatch: ReviewMemoryDispatch
): Promise<void> {
  dispatch({ type: "clear-started" });
  let cleared = false;
  try {
    cleared = await deps.onClear();
  } catch {
    cleared = false;
  }
  dispatch({ type: "clear-finished", cleared });
}
