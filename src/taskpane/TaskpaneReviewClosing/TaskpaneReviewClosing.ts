import { REVIEW_MEMORY_FAILURE_MESSAGE } from "../components/ReviewMemorySection/ReviewMemorySection.constants";
import { setTaskpaneReviewClosed, showTaskpaneStatus } from "../TaskpaneShellStore";

/**
 * Closes the author's review: runs the same clear operation Settings uses (which
 * also clears the cards on screen) and, once it succeeded, marks the review as
 * closed so the home screen says so. A refused or failed clear keeps the cards
 * and reports the failure. Resolves whether the review was closed.
 */
export async function closeReview(clearReviewMemory: () => Promise<boolean>): Promise<boolean> {
  let cleared = false;
  try {
    cleared = await clearReviewMemory();
  } catch {
    cleared = false;
  }
  if (cleared) {
    setTaskpaneReviewClosed(true);
  } else {
    showTaskpaneStatus(REVIEW_MEMORY_FAILURE_MESSAGE, "error");
  }
  return cleared;
}
