import * as React from "react";
import type { AnalysisHeroMagicProps } from "./AnalysisHeroMagic.types";

/**
 * Renders the wand and the three sparkles shared by the idle and in-progress
 * heroes. Each state animates them through the class names it passes in.
 */
export function AnalysisHeroMagic({
  wandClassName,
  sparkleClassNames,
}: AnalysisHeroMagicProps): React.JSX.Element {
  const [sparkle1, sparkle2, sparkle3] = sparkleClassNames;

  return (
    <>
      <g className={wandClassName}>
        <line
          stroke="currentColor"
          strokeLinecap="round"
          strokeWidth="4"
          x1="190"
          x2="148"
          y1="22"
          y2="64"
        />
        <path
          d="M 191 12 L 194.5 19 L 201.5 22 L 194.5 25 L 191 32 L 187.5 25 L 180.5 22 L 187.5 19 Z"
          fill="currentColor"
        />
      </g>

      <g className={sparkle1}>
        <path
          d="M218 56 L219.2 60.5 L223.5 61.7 L219.2 62.9 L218 67.4 L216.8 62.9 L212.5 61.7 L216.8 60.5 Z"
          fill="currentColor"
        />
      </g>
      <g className={sparkle2}>
        <path
          d="M28 96 L29 99.5 L32.5 100.5 L29 101.5 L28 105 L27 101.5 L23.5 100.5 L27 99.5 Z"
          fill="currentColor"
        />
      </g>
      <g className={sparkle3}>
        <circle cx="206" cy="108" fill="currentColor" r="2.5" />
      </g>
    </>
  );
}
