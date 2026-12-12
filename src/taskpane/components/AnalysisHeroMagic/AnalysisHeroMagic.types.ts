/** Props for the magic wand and sparkles drawn over the hero document. */
export type AnalysisHeroMagicProps = Readonly<{
  /** Class applied to the group that holds the wand. */
  wandClassName?: string;
  /** Classes for the three sparkles, in drawing order. */
  sparkleClassNames: readonly [string, string, string];
}>;
