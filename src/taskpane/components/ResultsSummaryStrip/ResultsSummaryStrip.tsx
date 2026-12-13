import * as React from "react";
import type { ResultsSummaryStripProps } from "./ResultsSummaryStrip.types";
import { buildResultsStripCopy } from "./ResultsSummaryStrip.helpers";
import { useResultsSummaryStrip } from "./ResultsSummaryStrip.hooks";

/**
 * Renders the green strip above the results that says how many changes were
 * marked in the document and how the style profile stands. It folds away by
 * itself; the results list is what the author came for.
 */
export function ResultsSummaryStrip({
  markedCount,
  profile,
  isFolding,
}: ResultsSummaryStripProps): React.JSX.Element {
  const classes = useResultsSummaryStrip(isFolding);
  const copy = buildResultsStripCopy(markedCount, profile);

  return (
    <div className={classes.root} data-testid="results-summary-strip" role="status">
      <svg aria-hidden="true" className={classes.icon} height="20" viewBox="0 0 20 20" width="20">
        <circle cx="10" cy="10" fill="currentColor" r="10" />
        <path
          d="M6 10.2l2.7 2.7L14.2 7.4"
          fill="none"
          stroke="#FFFFFF"
          strokeLinecap="round"
          strokeLinejoin="round"
          strokeWidth="1.8"
        />
      </svg>
      <div className={classes.text}>
        <span className={classes.title} data-testid="results-summary-strip-title">
          {copy.title}
        </span>
        <span className={classes.note} data-testid="results-summary-strip-note">
          {copy.note}
        </span>
      </div>
    </div>
  );
}
