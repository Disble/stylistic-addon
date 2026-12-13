import type { TaskpaneShellState } from "../../TaskpaneShellStore";
import type { AppSurfaceName, AppSurfaces } from "./App.types";

/**
 * Picks the one full-viewport surface the workflow shows. An analysis always
 * gets the waiting screen, whether or not an earlier review's cards were on
 * screen: they come back when it ends without results.
 */
export function resolveAppSurfaces(
  shellState: Pick<
    TaskpaneShellState,
    "analysisError" | "isAnalyzeLoading" | "isRestoringReview" | "progress"
  >,
  resultsVisible: boolean
): AppSurfaces {
  const isRunning = shellState.progress.visible || shellState.isAnalyzeLoading;

  const isHeroError = shellState.analysisError.visible && !isRunning && !resultsVisible;

  const isHeroProgress = !shellState.analysisError.visible && isRunning;

  const isIdle = !isRunning && !shellState.analysisError.visible && !resultsVisible;

  // The saved review is still unread: the empty home screen would flash before its cards.
  const isRestoringReview = isIdle && shellState.isRestoringReview;

  let surface: AppSurfaceName = "results";
  if (isRestoringReview) {
    surface = "restoring";
  } else if (isIdle) {
    surface = "idle";
  } else if (isHeroError) {
    surface = "error";
  } else if (isHeroProgress) {
    surface = "progress";
  }

  return { isHeroError, isHeroProgress, isIdle, isRestoringReview, surface };
}
