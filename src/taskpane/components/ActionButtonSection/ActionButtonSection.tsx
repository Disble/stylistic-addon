import * as React from "react";
import { Button, Spinner } from "@fluentui/react-components";
import type { ActionButtonSectionProps } from "./ActionButtonSection.types";

/** Renders a full-width action button, hidden when `isVisible` is false, that swaps its icon for a spinner and its label while loading. */
export function ActionButtonSection({
  appearance,
  label,
  loadingLabel,
  icon,
  buttonTestId,
  spinnerTestId,
  classes,
  isLoading,
  isVisible = true,
  onAction,
}: ActionButtonSectionProps): React.JSX.Element | null {
  if (!isVisible) {
    return null;
  }

  return (
    <div className={classes.root}>
      <Button
        appearance={appearance}
        aria-label={label}
        className={classes.button}
        data-testid={buttonTestId}
        disabled={isLoading}
        icon={isLoading ? <Spinner size="tiny" data-testid={spinnerTestId} /> : icon}
        onClick={() => {
          void onAction();
        }}
        type="button"
      >
        {isLoading ? loadingLabel : label}
      </Button>
    </div>
  );
}
