import * as React from "react";
import { Spinner } from "@fluentui/react-components";
import type { AnalysisMarkingCardProps } from "./AnalysisMarkingCard.types";
import { useAnalysisMarkingCard } from "./AnalysisMarkingCard.hooks";

/**
 * Renders the suggestion Word is marking: its category, the anchor struck
 * through followed by the new text (or highlighted for a comment), its
 * justification, and the tally of the suggestions already marked.
 */
export function AnalysisMarkingCard({
  card,
  tally,
}: AnalysisMarkingCardProps): React.JSX.Element {
  const classes = useAnalysisMarkingCard();

  return (
    <div className={classes.root} data-testid="analysis-marking">
      <div className={classes.card} data-testid="analysis-marking-card" key={card.id}>
        <div className={classes.header}>
          <span className={classes.category} data-testid="analysis-marking-category">
            {card.category}
          </span>
          <span className={classes.kind} data-testid="analysis-marking-kind">
            {card.kind}
          </span>
          <span aria-hidden="true" className={classes.spinner}>
            <Spinner size="extra-tiny" />
          </span>
        </div>
        <p className={classes.text}>
          {card.isComment ? (
            <mark className={classes.highlighted} data-testid="analysis-marking-highlighted">
              {card.anchor}
            </mark>
          ) : (
            <>
              <del className={classes.deleted} data-testid="analysis-marking-deleted">
                {card.anchor}
              </del>
              {card.suggestedText !== "" && (
                <>
                  {" "}
                  <ins className={classes.inserted} data-testid="analysis-marking-inserted">
                    {card.suggestedText}
                  </ins>
                </>
              )}
            </>
          )}
        </p>
        <p className={classes.why} data-testid="analysis-marking-why">
          {card.justification}
        </p>
      </div>
      <p className={classes.tally} data-testid="analysis-marking-tally">
        {tally}
      </p>
    </div>
  );
}
