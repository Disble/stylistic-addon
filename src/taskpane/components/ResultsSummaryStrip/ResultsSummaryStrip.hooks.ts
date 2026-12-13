import { mergeClasses } from "@fluentui/react-components";
import type { ResultsSummaryStripClasses } from "./ResultsSummaryStrip.types";
import { useResultsSummaryStripStyles } from "./ResultsSummaryStrip.styles";

/** Returns the strip's classes, adding the fold to the root once the strip is leaving. */
export function useResultsSummaryStrip(isFolding: boolean): ResultsSummaryStripClasses {
  const styles = useResultsSummaryStripStyles();
  return {
    ...styles,
    root: isFolding ? mergeClasses(styles.root, styles.folding) : styles.root,
  };
}
