import * as React from "react";
import { Button } from "@fluentui/react-components";
import { AnalysisCategoryPills } from "../AnalysisCategoryPills";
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
 * Waiting screen shown while the pipeline works and no result cards exist yet.
 * Everything stacks from the top, left-aligned: a header row (title, document
 * name, elapsed time), the quill and its page, the five-step journey, the
 * editor-voice headline, the pills, the suggestion being marked once Word
 * writes, then the actions pinned at the bottom. Cancelling asks for
 * confirmation first; the query retry stays one click.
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
    canCancel,
    loadPreferences,
    onCancelAnalysis,
  });
  if (!progress.visible) {
    return null;
  }

  const askHint = canCancel && !cancel.isConfirming ? view.cancelHint.ask : null;

  return (
    <section
      aria-labelledby={ANALYSIS_PROGRESS_TITLE_ID}
      className={classes.root}
      data-testid="analysis-progress-hero"
    >
      <div className={classes.header} data-testid="analysis-progress-hero-header">
        <div className={classes.titleBlock}>
          <h2
            className={classes.title}
            data-testid="analysis-progress-hero-title"
            id={ANALYSIS_PROGRESS_TITLE_ID}
          >
            {ANALYSIS_PROGRESS_TITLE}
          </h2>
          {view.documentTitle !== null && (
            <p className={classes.documentName} data-testid="analysis-progress-hero-document">
              {view.documentTitle}
            </p>
          )}
        </div>
        <span className={classes.elapsed} data-testid="analysis-progress-hero-elapsed">
          <span className={classes.srOnly}>{CANCEL_COPY.elapsed}</span>
          {view.elapsed}
        </span>
      </div>
      <div
        aria-live="polite"
        className={classes.srOnly}
        data-testid="analysis-progress-hero-live"
        role="status"
      >
        {view.announcement}
      </div>
      <AnalysisQuillStage label={view.headline} stage={view.stage} />
      <AnalysisJourney nodes={view.journey} trackPercent={view.trackPercent} />
      <div className={classes.now}>
        <span className={classes.headline} data-testid="analysis-progress-hero-headline">
          {view.headline}
        </span>
        <span className={classes.detail} data-testid="analysis-progress-hero-detail">
          {view.detail}
        </span>
      </div>
      {view.sections && <AnalysisSectionPills sections={view.sections} />}
      {view.categories && <AnalysisCategoryPills categories={view.categories} />}
      {view.card && view.tally !== null && (
        <AnalysisMarkingCard card={view.card} tally={view.tally} />
      )}
      {view.showInstructions && instructions !== null && (
        <AnalysisInstructionsExcerpt text={instructions} />
      )}
      <div className={classes.spacer} />
      <div className={classes.actions}>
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
              {view.cancelHint.confirm}
            </p>
          </>
        )}
        {askHint !== null && (
          <p className={classes.hint} data-testid="analysis-progress-hero-cancel-hint">
            {askHint}
          </p>
        )}
      </div>
    </section>
  );
}
