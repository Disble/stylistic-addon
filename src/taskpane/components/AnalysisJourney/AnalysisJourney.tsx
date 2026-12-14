import * as React from "react";
import { mergeClasses } from "@fluentui/react-components";
import { JOURNEY_ICONS } from "./AnalysisJourney.constants";
import type { AnalysisJourneyProps } from "./AnalysisJourney.types";
import { useAnalysisJourney } from "./AnalysisJourney.hooks";

/**
 * Renders the six-node journey (Texto to Marcado) with its filling track. Only
 * the active node shows its label; screen readers still hear every label.
 */
export function AnalysisJourney({ nodes, trackPercent }: AnalysisJourneyProps): React.JSX.Element {
  const classes = useAnalysisJourney();

  return (
    <div className={classes.root} data-testid="analysis-journey">
      <div className={classes.track}>
        <div
          className={classes.trackFill}
          data-testid="analysis-journey-track-fill"
          style={{ width: `${trackPercent}%` }}
        />
      </div>
      {nodes.map((node) => {
        const isActive = node.status === "active";
        const circle = {
          done: classes.circleDone,
          skipped: classes.circleDone,
          active: classes.circleActive,
          pending: classes.circlePending,
        }[node.status];

        return (
          <div
            className={classes.node}
            data-node={node.id}
            data-status={node.status}
            data-testid="analysis-journey-node"
            key={node.id}
          >
            <div className={classes.circleWrap}>
              {isActive && <div className={classes.ring} data-testid="analysis-journey-ring" />}
              <div
                className={mergeClasses(classes.circle, circle)}
                data-testid="analysis-journey-circle"
              >
                <svg
                  aria-hidden="true"
                  fill="none"
                  height="16"
                  stroke="currentColor"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  strokeWidth="1.5"
                  viewBox="0 0 16 16"
                  width="16"
                >
                  {JOURNEY_ICONS[node.id].map((path) => (
                    <path d={path} key={path} />
                  ))}
                </svg>
              </div>
            </div>
            <span
              className={mergeClasses(
                classes.label,
                isActive ? classes.labelActive : classes.srOnly
              )}
              data-testid="analysis-journey-label"
            >
              <span className={classes.srOnly}>{node.srPrefix}</span>
              {node.label}
            </span>
          </div>
        );
      })}
    </div>
  );
}
