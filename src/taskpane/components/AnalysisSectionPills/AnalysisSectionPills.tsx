import * as React from "react";
import { mergeClasses } from "@fluentui/react-components";
import type { AnalysisSectionPillsProps } from "./AnalysisSectionPills.types";
import { useAnalysisSectionPills } from "./AnalysisSectionPills.hooks";

/** Renders the Leyendo / Anotando / Repasando pills of the pass in progress. */
export function AnalysisSectionPills({ sections }: AnalysisSectionPillsProps): React.JSX.Element {
  const classes = useAnalysisSectionPills();

  return (
    <div className={classes.root} data-testid="analysis-section-pills">
      {sections.map((pill) => (
        <span
          className={mergeClasses(
            classes.pill,
            pill.status === "active" && classes.pillActive,
            pill.status === "done" && classes.pillDone
          )}
          data-section={pill.section}
          data-status={pill.status}
          data-testid="analysis-section-pill"
          key={pill.section}
        >
          <span
            className={mergeClasses(
              classes.dot,
              pill.status === "done" && classes.dotDone,
              pill.status === "active" && classes.dotActive
            )}
          />
          <span className={classes.srOnly}>{pill.srPrefix}</span>
          {pill.label}
        </span>
      ))}
    </div>
  );
}
