import * as React from "react";
import { Field, Switch } from "@fluentui/react-components";
import {
  APPLY_FAILURE_REPORTING_DESCRIPTION,
  APPLY_FAILURE_REPORTING_LABEL,
} from "./ApplyFailureReportingSection.constants";
import { useApplyFailureReportingSection } from "./ApplyFailureReportingSection.hooks";
import type { ApplyFailureReportingSectionProps } from "./ApplyFailureReportingSection.types";

/**
 * Renders the switch that lets the user decide whether suggestions Word could
 * not apply are reported to the hub. Purely presentational: the draft and its
 * persistence live in the parent settings view.
 */
export function ApplyFailureReportingSection({
  checked,
  isDisabled,
  onChange,
}: ApplyFailureReportingSectionProps): React.JSX.Element {
  const classes = useApplyFailureReportingSection();

  return (
    <div className={classes.root}>
      <Field hint={APPLY_FAILURE_REPORTING_DESCRIPTION}>
        <Switch
          checked={checked}
          data-testid="apply-failure-reporting-switch"
          disabled={isDisabled}
          label={APPLY_FAILURE_REPORTING_LABEL}
          onChange={(_event, data) => onChange(data.checked)}
        />
      </Field>
    </div>
  );
}
