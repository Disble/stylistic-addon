/** Geometry of one placeholder text line drawn on the hero document. */
export type AnalysisHeroDocumentLine = Readonly<{
  y: number;
  width: number;
  opacity: number;
}>;

/** Props for the placeholder text lines of the hero document. */
export type AnalysisHeroDocumentLinesProps = Readonly<{
  /** One class name per line, top to bottom; lines without an entry stay unstyled. */
  lineClassNames?: readonly (string | undefined)[];
}>;
