import type { WordCommentsSectionClasses } from "./WordCommentsSection.types";
import { useWordCommentsSectionStyles } from "./WordCommentsSection.styles";

/** Returns Griffel classes for the Word comments section. */
export function useWordCommentsSection(): WordCommentsSectionClasses {
  const styles = useWordCommentsSectionStyles();
  return {
    root: styles.root,
  };
}
