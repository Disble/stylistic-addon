import type { SwitchSectionProps } from "../SwitchSection";

/** Props required to render the Word comments switch. */
export type WordCommentsSectionProps = Pick<
  SwitchSectionProps,
  "checked" | "isDisabled" | "onChange"
>;
