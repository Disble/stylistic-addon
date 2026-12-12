import * as React from "react";
import { Body1, Button } from "@fluentui/react-components";
import type { ReviewToastProps } from "./ReviewToast.types";
import { useReviewToast } from "./ReviewToast.hooks";

/** Renders a temporary floating notice, with an optional action such as "Deshacer". */
export function ReviewToast({
  actionLabel,
  message,
  onAction,
}: ReviewToastProps): React.JSX.Element {
  const classes = useReviewToast();

  return (
    <div aria-live="polite" className={classes.root} data-testid="review-toast" role="status">
      <Body1 className={classes.message}>{message}</Body1>
      {actionLabel ? (
        <Button
          appearance="transparent"
          className={classes.action}
          data-testid="review-toast-action"
          onClick={onAction}
          size="small"
          type="button"
        >
          {actionLabel}
        </Button>
      ) : null}
    </div>
  );
}
