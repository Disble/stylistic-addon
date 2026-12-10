/** Props required to render the Word comments switch. */
export type WordCommentsSectionProps = Readonly<{
  checked: boolean;
  isDisabled: boolean;
  onChange: (checked: boolean) => void;
}>;

/** Griffel class slots consumed by the Word comments section. */
export type WordCommentsSectionClasses = Readonly<{
  root: string;
}>;
