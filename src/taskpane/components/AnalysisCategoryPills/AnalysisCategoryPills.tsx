import * as React from "react";
import { mergeClasses } from "@fluentui/react-components";
import type { AnalysisCategoryPillsProps } from "./AnalysisCategoryPills.types";
import { useAnalysisCategoryPills } from "./AnalysisCategoryPills.hooks";

/**
 * Renders the editorial category pills of the correction pass. They are
 * illustration, not data, so a screen reader skips them.
 */
export function AnalysisCategoryPills({
  categories,
}: AnalysisCategoryPillsProps): React.JSX.Element {
  const classes = useAnalysisCategoryPills();

  return (
    <div aria-hidden="true" className={classes.root} data-testid="analysis-category-pills">
      {categories.map((pill) => (
        <span
          className={mergeClasses(
            classes.pill,
            pill.tone === "focus" && classes.pillFocus,
            pill.tone === "lit" && classes.pillLit,
            pill.tone === "seen" && classes.pillSeen
          )}
          data-testid="analysis-category-pill"
          data-tone={pill.tone}
          key={pill.key}
        >
          {pill.label}
        </span>
      ))}
    </div>
  );
}
