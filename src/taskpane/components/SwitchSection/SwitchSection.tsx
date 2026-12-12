import * as React from "react";
import { Field, Switch } from "@fluentui/react-components";
import { useSwitchSection } from "./SwitchSection.hooks";
import type { SwitchSectionProps } from "./SwitchSection.types";

/**
 * Renders a labelled switch with a hint. Purely presentational: the draft and
 * its persistence live in the parent settings view, and each setting supplies
 * only its own copy and test id.
 */
export function SwitchSection({
  checked,
  hint,
  isDisabled,
  label,
  onChange,
  testId,
}: SwitchSectionProps): React.JSX.Element {
  const classes = useSwitchSection();

  return (
    <div className={classes.root}>
      <Field hint={hint}>
        <Switch
          checked={checked}
          data-testid={testId}
          disabled={isDisabled}
          label={label}
          onChange={(_event, data) => onChange(data.checked)}
        />
      </Field>
    </div>
  );
}
