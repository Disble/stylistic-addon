import * as React from "react";
import { Button, Field, ProgressBar, mergeClasses } from "@fluentui/react-components";
import { AnalysisHeroDocumentIllustration } from "../AnalysisHeroDocumentIllustration";
import { AnalysisHeroDocumentLines } from "../AnalysisHeroDocumentLines";
import { AnalysisHeroMagic } from "../AnalysisHeroMagic";
import { AnalysisHeroShell } from "../AnalysisHeroShell";
import { ANALYSIS_PROGRESS_TITLE_ID } from "./AnalysisProgressHero.constants";
import type { AnalysisProgressHeroProps } from "./AnalysisProgressHero.types";
import { useAnalysisProgressHero } from "./AnalysisProgressHero.hooks";

/**
 * Hero-shaped analysis-in-progress surface shown while the pipeline is working
 * and no result cards exist yet. Mirrors the idle / error hero composition:
 * centered animated illustration, Fluent typography stack, contextual progress
 * bar, and a stacked action area where Cancel and Retry-query CTAs live as
 * full-width buttons aligned with the rest of the workflow surfaces.
 */
export function AnalysisProgressHero({
  progress,
  onCancelAnalysis,
  onRetryAnalysisQuery,
}: AnalysisProgressHeroProps): React.JSX.Element | null {
  const classes = useAnalysisProgressHero();
  if (!progress.visible) {
    return null;
  }

  const total = progress.total > 0 ? progress.total : 1;
  const value = Math.min(progress.current, total);
  const canCancel =
    progress.asyncSession.phase === "polling" && progress.asyncSession.activeAnalysisId !== null;
  const canRetryQuery =
    progress.asyncSession.phase === "retryable-failure" &&
    progress.asyncSession.retryableAnalysisId !== null;

  const lineClassNames = [
    classes.illustrationLineDelay1,
    classes.illustrationLineDelay2,
    classes.illustrationLineDelay3,
    classes.illustrationLineDelay4,
    classes.illustrationLineDelay5,
    classes.illustrationLineDelay6,
  ].map((delay) => mergeClasses(classes.illustrationLine, delay));
  const sparkleClassNames = [
    classes.illustrationSparkle1,
    classes.illustrationSparkle2,
    classes.illustrationSparkle3,
  ].map((variant) => mergeClasses(classes.illustrationSparkle, variant)) as [
    string,
    string,
    string,
  ];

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
              Reintentar consulta
            </Button>
          )}
          {canCancel && (
            <Button
              appearance={canRetryQuery ? "subtle" : "secondary"}
              className={classes.primaryButton}
              data-testid="analysis-progress-hero-cancel-button"
              onClick={() => {
                void onCancelAnalysis();
              }}
              size="large"
              type="button"
            >
              Cancelar
            </Button>
          )}
        </>
      }
      illustration={
        <AnalysisHeroDocumentIllustration
          documentClassName={classes.illustrationDoc}
          svgClassName={classes.illustration}
        >
          <AnalysisHeroDocumentLines lineClassNames={lineClassNames} />
          <AnalysisHeroMagic
            sparkleClassNames={sparkleClassNames}
            wandClassName={classes.illustrationWand}
          />
        </AnalysisHeroDocumentIllustration>
      }
      message={progress.message}
      messageSupplement={
        <Field className={classes.progressField} validationState="none">
          <ProgressBar
            aria-label="Progreso del análisis"
            data-testid="analysis-progress-hero-bar"
            max={total}
            value={value}
          />
        </Field>
      }
      sectionLabelledById={ANALYSIS_PROGRESS_TITLE_ID}
      testId="analysis-progress-hero"
      title="Analizando tu texto"
    />
  );
}
