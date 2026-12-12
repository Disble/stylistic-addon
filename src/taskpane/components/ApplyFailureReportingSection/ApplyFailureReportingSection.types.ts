import type { SwitchSectionProps } from "../SwitchSection";

/** Props required to render the apply-failure reporting switch. */
export type ApplyFailureReportingSectionProps = Pick<
  SwitchSectionProps,
  "checked" | "isDisabled" | "onChange"
>;
