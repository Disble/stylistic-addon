import * as React from "react";
import { SwitchSection } from "../SwitchSection";
import { WORD_COMMENTS_SWITCH } from "./WordCommentsSection.constants";
import type { WordCommentsSectionProps } from "./WordCommentsSection.types";

/** Renders the switch that decides whether applied suggestions add Word comments. */
export function WordCommentsSection(props: WordCommentsSectionProps): React.JSX.Element {
  return <SwitchSection {...WORD_COMMENTS_SWITCH} {...props} />;
}
