import { useAnalysisHeroShell } from "../AnalysisHeroShell";
import { useHeroEmptyStateStyles } from "./HeroEmptyState.styles";
import type { HeroEmptyStateClasses } from "./HeroEmptyState.types";

/**
 * Returns Griffel classes for the hero empty-state surface. The frame
 * (root, illustration wrapper and actions) comes from the shared hero shell,
 * so the idle state keeps the exact layout of the other hero states.
 */
export function useHeroEmptyState(): HeroEmptyStateClasses {
  const shell = useAnalysisHeroShell();
  const styles = useHeroEmptyStateStyles();
  return {
    ...styles,
    root: shell.root,
    illustrationWrapper: shell.illustrationWrapper,
    actions: shell.actions,
  };
}
