import * as React from "react";
import { Button, Caption1 } from "@fluentui/react-components";
import { AnalysisCategoryPills } from "../AnalysisCategoryPills";
import { AnalysisHeroShell } from "../AnalysisHeroShell";
import { AnalysisInstructionsExcerpt } from "../AnalysisInstructionsExcerpt";
import { AnalysisJourney } from "../AnalysisJourney";
import { AnalysisMarkingCard } from "../AnalysisMarkingCard";
import { AnalysisQuillStage } from "../AnalysisQuillStage";
import { AnalysisSectionPills } from "../AnalysisSectionPills";
import {
  ANALYSIS_PROGRESS_TITLE,
  ANALYSIS_PROGRESS_TITLE_ID,
  CANCEL_COPY,
} from "./AnalysisProgressHero.constants";
import type { AnalysisProgressHeroProps } from "./AnalysisProgressHero.types";
import { resolveHeroActions } from "./AnalysisProgressHero.helpers";
import { useAnalysisProgressHero } from "./AnalysisProgressHero.hooks";

/**
 * Waiting screen shown while the pipeline works and no result cards exist yet:
 * the quill and its page, the five-step journey, an editor-voice headline, the
 * suggestion being marked once Word writes, and the actions. Cancelling asks
 * for confirmation first; the query retry stays one click.
 */
export function AnalysisProgressHero({
  progress,
  waiting,
  loadPreferences,
  onCancelAnalysis,
  onRetryAnalysisQuery,
}: AnalysisProgressHeroProps): React.JSX.Element | null {
  const { canCancel, canRetryQuery } = resolveHeroActions(progress.asyncSession);
  const { classes, view, instructions, cancel } = useAnalysisProgressHero({
    waiting,
    pipelineMessage: progress.message,
    canCancel,
    loadPreferences,
    onCancelAnalysis,
  });
  if (!progress.visible) {
    return null;
  }

  return (
    <AnalysisHeroShell
      actions={
        <>
          {canRetryQuery && (
            <Button
              appearance="primary"
              className={classes.primaryButton}
              data-testid="analysis-progress-hero-retry-query-button"
              onClick={() => {
                void onRetryAnalysisQuery();
              }}
              size="large"
              type="button"
            >
              {CANCEL_COPY.retryQuery}
            </Button>
          )}
          {canCancel && !cancel.isConfirming && (
            <Button
              appearance={canRetryQuery ? "subtle" : "secondary"}
              className={classes.primaryButton}
              data-testid="analysis-progress-hero-cancel-button"
              onClick={cancel.ask}
              size="large"
              type="button"
            >
              {CANCEL_COPY.ask}
            </Button>
          )}
          {canCancel && cancel.isConfirming && (
            <>
              <Button
                appearance="primary"
                className={classes.primaryButton}
                data-testid="analysis-progress-hero-keep-waiting-button"
                onClick={cancel.keepWaiting}
                size="large"
                type="button"
              >
                {CANCEL_COPY.keepWaiting}
              </Button>
              <Button
                appearance="secondary"
                className={classes.primaryButton}
                data-testid="analysis-progress-hero-confirm-cancel-button"
                onClick={cancel.confirm}
                size="large"
                type="button"
              >
                {CANCEL_COPY.confirm}
              </Button>
              <p className={classes.hint} data-testid="analysis-progress-hero-cancel-hint">
                {CANCEL_COPY.hint}
              </p>
            </>
          )}
        </>
      }
      illustration={
        <>
          <span className={classes.elapsed} data-testid="analysis-progress-hero-elapsed">
            <span className={classes.srOnly}>{CANCEL_COPY.elapsed}</span>
            {view.elapsed}
          </span>
          <AnalysisQuillStage label={view.headline} stage={view.stage} />
          <AnalysisJourney nodes={view.journey} trackPercent={view.trackPercent} />
        </>
      }
      message={view.headline}
      messageSupplement={
        <div className={classes.supplement}>
          <Caption1 className={classes.detail} data-testid="analysis-progress-hero-detail">
            {view.detail}
          </Caption1>
          {view.sections && <AnalysisSectionPills sections={view.sections} />}
          {view.categories && <AnalysisCategoryPills categories={view.categories} />}
          {view.card && view.tally !== null && (
            <AnalysisMarkingCard card={view.card} tally={view.tally} />
          )}
          {view.showInstructions && instructions !== null && (
            <AnalysisInstructionsExcerpt text={instructions} />
          )}
          <div
            aria-live="polite"
            className={classes.srOnly}
            data-testid="analysis-progress-hero-live"
            role="status"
          >
            {view.announcement}
          </div>
        </div>
      }
      sectionLabelledById={ANALYSIS_PROGRESS_TITLE_ID}
      testId="analysis-progress-hero"
      title={ANALYSIS_PROGRESS_TITLE}
    />
  );
}
