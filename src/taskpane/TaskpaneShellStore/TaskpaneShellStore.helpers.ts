import { getTaskpaneAsyncAnalysisSessionState } from "../TaskpaneAsyncAnalysisSession";
import { useTaskpaneShellStore } from "./TaskpaneShellStore.constants";
import type { TaskpaneShellProgress } from "./TaskpaneShellStore.types";

/**
 * Merges a patch into the progress sub-state and refreshes its async session
 * snapshot, so every progress transition rehydrates the session the same way.
 */
export function patchTaskpaneProgress(patch: Partial<TaskpaneShellProgress>): void {
  useTaskpaneShellStore.setState((state) => ({
    progress: {
      ...state.progress,
      ...patch,
      asyncSession: getTaskpaneAsyncAnalysisSessionState(),
    },
  }));
}
