import * as React from "react";
import { Skeleton, SkeletonItem } from "@fluentui/react-components";
import {
  REVIEW_RESTORING_LABEL,
  REVIEW_RESTORING_PLACEHOLDER_KEYS,
} from "./ReviewRestoringSkeleton.constants";
import { useReviewRestoringSkeleton } from "./ReviewRestoringSkeleton.hooks";

/**
 * Placeholder shown when the pane opens, while the review saved in the
 * document is read. It stands in for the results panel so the pane does not
 * flash the empty home screen before the restored cards replace it.
 */
export function ReviewRestoringSkeleton(): React.JSX.Element {
  const classes = useReviewRestoringSkeleton();

  return (
    <Skeleton
      aria-label={REVIEW_RESTORING_LABEL}
      className={classes.root}
      data-testid="review-restoring"
    >
      <SkeletonItem size={16} />
      {REVIEW_RESTORING_PLACEHOLDER_KEYS.map((key) => (
        <div className={classes.card} key={key}>
          <SkeletonItem size={12} />
          <SkeletonItem size={20} />
          <SkeletonItem size={12} />
          <div className={classes.actions}>
            <SkeletonItem className={classes.action} size={24} />
            <SkeletonItem className={classes.action} size={24} />
          </div>
        </div>
      ))}
    </Skeleton>
  );
}
