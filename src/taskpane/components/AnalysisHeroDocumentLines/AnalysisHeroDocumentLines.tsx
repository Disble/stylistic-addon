import * as React from "react";
import { ANALYSIS_HERO_DOCUMENT_LINES } from "./AnalysisHeroDocumentLines.constants";
import type { AnalysisHeroDocumentLinesProps } from "./AnalysisHeroDocumentLines.types";

/** Renders the placeholder text lines shared by every hero document illustration. */
export function AnalysisHeroDocumentLines({
  lineClassNames,
}: AnalysisHeroDocumentLinesProps): React.JSX.Element {
  return (
    <>
      {ANALYSIS_HERO_DOCUMENT_LINES.map((line, index) => (
        <rect
          className={lineClassNames?.[index]}
          fill="currentColor"
          height="5"
          key={line.y}
          opacity={line.opacity}
          rx="2.5"
          width={line.width}
          x="68"
          y={line.y}
        />
      ))}
    </>
  );
}
