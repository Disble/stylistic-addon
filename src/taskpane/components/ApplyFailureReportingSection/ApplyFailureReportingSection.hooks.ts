import type { ApplyFailureReportingSectionClasses } from "./ApplyFailureReportingSection.types";
import { useApplyFailureReportingSectionStyles } from "./ApplyFailureReportingSection.styles";

/** Returns Griffel classes for the apply-failure reporting section. */
export function useApplyFailureReportingSection(): ApplyFailureReportingSectionClasses {
  const styles = useApplyFailureReportingSectionStyles();
  return {
    root: styles.root,
  };
}
