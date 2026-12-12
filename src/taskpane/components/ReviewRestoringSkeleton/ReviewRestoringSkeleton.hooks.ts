import { useReviewRestoringSkeletonStyles } from "./ReviewRestoringSkeleton.styles";
import type { ReviewRestoringSkeletonClasses } from "./ReviewRestoringSkeleton.types";

/** Returns Griffel classes for the review-restoring skeleton. */
export function useReviewRestoringSkeleton(): ReviewRestoringSkeletonClasses {
  const styles = useReviewRestoringSkeletonStyles();
  return {
    root: styles.root,
    card: styles.card,
    actions: styles.actions,
    action: styles.action,
  };
}
