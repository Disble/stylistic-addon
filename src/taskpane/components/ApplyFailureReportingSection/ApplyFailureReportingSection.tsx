import * as React from "react";
import { SwitchSection } from "../SwitchSection";
import { APPLY_FAILURE_REPORTING_SWITCH } from "./ApplyFailureReportingSection.constants";
import type { ApplyFailureReportingSectionProps } from "./ApplyFailureReportingSection.types";

/** Renders the switch that decides whether suggestions Word could not apply are reported to the hub. */
export function ApplyFailureReportingSection(
  props: ApplyFailureReportingSectionProps
): React.JSX.Element {
  return <SwitchSection {...APPLY_FAILURE_REPORTING_SWITCH} {...props} />;
}
