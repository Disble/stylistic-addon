import * as React from "react";
import { Field, Switch } from "@fluentui/react-components";
import { WORD_COMMENTS_HINT, WORD_COMMENTS_LABEL } from "./WordCommentsSection.constants";
import { useWordCommentsSection } from "./WordCommentsSection.hooks";
import type { WordCommentsSectionProps } from "./WordCommentsSection.types";

/**
 * Renders the switch that decides whether applied suggestions add Word
 * comments. Purely presentational: the draft and its persistence live in the
 * parent settings view.
 */
export function WordCommentsSection({
  checked,
  isDisabled,
  onChange,
}: WordCommentsSectionProps): React.JSX.Element {
  const classes = useWordCommentsSection();

  return (
    <div className={classes.root}>
      <Field hint={WORD_COMMENTS_HINT}>
        <Switch
          checked={checked}
          data-testid="word-comments-switch"
          disabled={isDisabled}
          label={WORD_COMMENTS_LABEL}
          onChange={(_event, data) => onChange(data.checked)}
        />
      </Field>
    </div>
  );
}
