import type { UserCorrectionPreferences } from "../../domain/user-preferences/UserCorrectionPreferences.types";
import {
  getTaskpaneShellState,
  setTaskpaneCleanupLoading,
  setTaskpaneCleanupVisible,
  setTaskpaneDisableTrackChangesCtaVisible,
  setTaskpaneDisableTrackChangesLoading,
  showTaskpaneStatus,
} from "../TaskpaneShellStore";
import { whenResultsPanelResolutionsIdle } from "../ResultsPanelStore";
import { toTaskpaneUserMessage } from "../TaskpaneError";
import {
  bootstrapAnalysisProfile,
  bootstrapApplyFailureReporting,
  bootstrapWordComments,
  refreshTrackChangesCtaVisibility,
  restoreReviewLedger,
} from "./TaskpaneBootstrap.helpers";
import type {
  SaveTaskpanePreferencesHandler,
  TaskpaneBootstrapRuntime,
} from "./TaskpaneBootstrap.types";

/** Syncs cleanup CTA visibility with the authoritative document state. */
export async function refreshCleanupVisibility(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  try {
    const { deletable } = await runtime.documentPort.getCleanupPreview();
    setTaskpaneCleanupVisible(deletable > 0);
  } catch (error) {
    console.warn("⚠️ [Taskpane] No se pudo calcular la visibilidad de limpieza:", error);
  }
}

/** Initializes taskpane-side subscriptions and store hydration once React is mounted. */
export function bootstrapTaskpane(runtime: TaskpaneBootstrapRuntime): void {
  void bootstrapAnalysisProfile(runtime);
  void bootstrapApplyFailureReporting(runtime);
  void bootstrapWordComments(runtime);
  void refreshCleanupVisibility(runtime);
  void refreshTrackChangesCtaVisibility(runtime);
  void restoreReviewLedger(runtime);
  runtime.documentPort.subscribeSelectionChanges(runtime.onSelectionSnapshot);
}

/** Loads the user's correction preferences from the backend-backed settings port. */
export async function handleLoadPreferences(
  runtime: TaskpaneBootstrapRuntime
): Promise<UserCorrectionPreferences> {
  return runtime.userCorrectionPreferencesPort.load();
}

/**
 * Persists the settings draft: the correction instructions first (the hub is
 * the step most likely to fail), then the analysis profile and the
 * apply-failure reporting choice, committed to the shell store on success.
 */
export function handleSavePreferences(
  runtime: TaskpaneBootstrapRuntime
): SaveTaskpanePreferencesHandler {
  return async ({
    correctionInstructions,
    analysisProfile,
    reportApplyFailures,
    insertWordComments,
  }) => {
    const result = await runtime.userCorrectionPreferencesPort.save(correctionInstructions);
    await Promise.all([
      runtime.userPreferencesPort.setAnalysisProfile(analysisProfile),
      runtime.userPreferencesPort.setApplyFailureReporting(reportApplyFailures),
      runtime.userPreferencesPort.setWordComments(insertWordComments),
    ]);
    runtime.setSelectedGenero(analysisProfile);
    runtime.setReportApplyFailures(reportApplyFailures);
    runtime.setInsertWordComments(insertWordComments);
    return result;
  };
}

/** Cleans up resolved Stylistic comments from the active document. */
export async function handleCleanup(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  console.log("🧽 [Taskpane] Iniciando limpieza de comentarios resueltos...");
  if (getTaskpaneShellState().isCleanupLoading) {
    return;
  }

  setTaskpaneCleanupLoading(true);
  try {
    await whenResultsPanelResolutionsIdle();
    const { deleted, kept } = await runtime.documentPort.cleanupResolvedComments();
    console.log(`🧽 [Taskpane] Limpieza: ${deleted} eliminados, ${kept} conservados`);
    showTaskpaneStatus(`${deleted} comentario(s) eliminado(s), ${kept} conservado(s).`, "success");
    setTaskpaneCleanupVisible(kept > 0);
  } catch (error) {
    showTaskpaneStatus(toTaskpaneUserMessage(error), "error");
  } finally {
    setTaskpaneCleanupLoading(false);
  }
}

/** Disables Track Changes through the review-session workflow and refreshes CTA state. */
export async function handleDisableTrackChanges(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  if (getTaskpaneShellState().isDisableTrackChangesLoading) {
    return;
  }

  setTaskpaneDisableTrackChangesLoading(true);
  try {
    await whenResultsPanelResolutionsIdle();
    const taskpaneState = await runtime.reviewSessionMediator.disableTrackChanges();
    setTaskpaneDisableTrackChangesCtaVisible(taskpaneState.showDisableTrackChangesCta);
    showTaskpaneStatus("Control de cambios desactivado.", "success");
  } catch (error) {
    showTaskpaneStatus(toTaskpaneUserMessage(error), "error");
  } finally {
    setTaskpaneDisableTrackChangesLoading(false);
  }
}
