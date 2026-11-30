/** Props required to render the apply-failure reporting switch. */
export type ApplyFailureReportingSectionProps = Readonly<{
  checked: boolean;
  isDisabled: boolean;
  onChange: (checked: boolean) => void;
}>;

/** Griffel class slots consumed by the apply-failure reporting section. */
export type ApplyFailureReportingSectionClasses = Readonly<{
  root: string;
}>;
