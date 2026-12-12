import { useReviewToastStyles } from "./ReviewToast.styles";
import type { ReviewToastClasses } from "./ReviewToast.types";

/** Returns Griffel classes for the floating toast. */
export function useReviewToast(): ReviewToastClasses {
  const styles = useReviewToastStyles();
  return {
    root: styles.root,
    message: styles.message,
    action: styles.action,
  };
}
