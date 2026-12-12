import * as React from "react";
import { AnalysisHeroDocumentIllustration } from "../AnalysisHeroDocumentIllustration";
import { AnalysisHeroDocumentLines } from "../AnalysisHeroDocumentLines";
import { AnalysisHeroMagic } from "../AnalysisHeroMagic";
import type { HeroEmptyStateProps } from "./HeroEmptyState.types";
import { useHeroEmptyState } from "./HeroEmptyState.hooks";

/**
 * First-impression surface shown when the taskpane is idle (no analysis
 * running, no progress, no rendered results). Centers a brand illustration
 * with a short headline and exposes the primary CTA(s) below it via
 * `children` so the analyze flow stays visually associated with the artwork.
 *
 * The inline SVG paints a stylized document plus a magic wand and three
 * sparkles. It uses `currentColor` so the wrapper themes it via Fluent's
 * brand foreground token. Sparkle classes are wired in from the parent
 * Griffel hook so animation timings live next to the rest of the styles.
 */
export function HeroEmptyState({
  children,
  statusMessage,
}: HeroEmptyStateProps): React.JSX.Element {
  const classes = useHeroEmptyState();

  return (
    <section
      aria-labelledby="hero-empty-state-title"
      className={classes.root}
      data-testid="hero-empty-state"
    >
      <div className={classes.illustrationWrapper}>
        <AnalysisHeroDocumentIllustration svgClassName={classes.illustration}>
          <AnalysisHeroDocumentLines />
          <AnalysisHeroMagic
            sparkleClassNames={[classes.sparkle1, classes.sparkle2, classes.sparkle3]}
          />
        </AnalysisHeroDocumentIllustration>
        <div>
          <h2 className={classes.title} id="hero-empty-state-title">
            Listo para revisar tu texto
          </h2>
          <p className={classes.subtitle}>
            Analiza el documento completo o selecciona un fragmento para empezar.
          </p>
          {statusMessage ? (
            <p className={classes.status} data-testid="hero-status" role="status">
              {statusMessage}
            </p>
          ) : null}
        </div>
      </div>
      <div className={classes.actions}>{children}</div>
    </section>
  );
}
