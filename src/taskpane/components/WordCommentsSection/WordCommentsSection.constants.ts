import type { SwitchSectionContent } from "../SwitchSection";

/** Visible label of the Word comments switch. */
const WORD_COMMENTS_LABEL = "Insertar comentarios en Word";

/** One-line hint under the switch: what turning it off does, nothing more. */
const WORD_COMMENTS_HINT = "Si lo desactivas, las sugerencias no añaden comentarios en Word.";

/** Copy and test id the shared switch section renders for the Word comments setting. */
export const WORD_COMMENTS_SWITCH: SwitchSectionContent = {
  label: WORD_COMMENTS_LABEL,
  hint: WORD_COMMENTS_HINT,
  testId: "word-comments-switch",
};
