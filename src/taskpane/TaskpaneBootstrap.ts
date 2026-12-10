import { isApplyFailureReportingEnabled } from "../domain/diagnostics/PreferenceGatedApplyFailureDiagnostics";
import type { AnalysisProfileId } from "../domain/Profile.types";
import type { UserCorrectionPreferences } from "../domain/user-preferences/UserCorrectionPreferences.types";
import {
  getTaskpaneShellState,
  setTaskpaneCleanupLoading,
  setTaskpaneCleanupVisible,
  setTaskpaneDisableTrackChangesCtaVisible,
  setTaskpaneDisableTrackChangesLoading,
  setTaskpaneRestoringReview,
  showTaskpaneStatus,
} from "./TaskpaneShellStore";
import { restoreResultsPanel, whenResultsPanelResolutionsIdle } from "./ResultsPanelStore";
import { toTaskpaneUserMessage } from "./TaskpaneError.helpers";
import type {
  SaveTaskpanePreferencesHandler,
  TaskpaneBootstrapRuntime,
} from "./TaskpaneBootstrap.types";

/** Narrows persisted storage values to supported analysis-profile identifiers. */
function isSupportedAnalysisProfile(
  value: string,
  supportedAnalysisProfiles: readonly AnalysisProfileId[]
): value is AnalysisProfileId {
  return supportedAnalysisProfiles.includes(value as AnalysisProfileId);
}

/** Loads the user's persisted analysis profile into the shell store. */
async function bootstrapAnalysisProfile(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  try {
    const stored = await runtime.userPreferencesPort.getAnalysisProfile();
    if (stored && isSupportedAnalysisProfile(stored, runtime.supportedAnalysisProfiles)) {
      runtime.setSelectedGenero(stored);
    }
  } catch (error) {
    console.warn("⚠️ [Taskpane] No se pudo restaurar el perfil de análisis:", error);
  }
}

/** Loads the user's apply-failure reporting choice into the shell store. */
async function bootstrapApplyFailureReporting(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  try {
    const stored = await runtime.userPreferencesPort.getApplyFailureReporting();
    runtime.setReportApplyFailures(isApplyFailureReportingEnabled(stored));
  } catch (error) {
    console.warn("⚠️ [Taskpane] No se pudo restaurar el envío de fallos al hub:", error);
  }
}

/** Hydrates the Word comments choice; on unless the user turned it off. */
async function bootstrapWordComments(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  try {
    const stored = await runtime.userPreferencesPort.getWordComments();
    runtime.setInsertWordComments(stored ?? true);
  } catch (error) {
    console.warn(
      "⚠️ [Taskpane] No se pudo restaurar la preferencia de comentarios de Word:",
      error
    );
  }
}

/** Syncs cleanup CTA visibility with the authoritative document state. */
export async function refreshCleanupVisibility(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  try {
    const { deletable } = await runtime.documentPort.getCleanupPreview();
    setTaskpaneCleanupVisible(deletable > 0);
  } catch (error) {
    console.warn("⚠️ [Taskpane] No se pudo calcular la visibilidad de limpieza:", error);
  }
}

/** Rehydrates Track Changes CTA visibility from the review-session mediator. */
async function refreshTrackChangesCtaVisibility(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  try {
    const taskpaneState = await runtime.reviewSessionMediator.rehydrateTaskpaneState();
    setTaskpaneDisableTrackChangesCtaVisible(taskpaneState.showDisableTrackChangesCta);
  } catch (error) {
    console.warn(
      "⚠️ [Taskpane] No se pudo calcular la visibilidad del CTA de Track Changes:",
      error
    );
  }
}

/**
 * Shows the cards of the review the document remembers, once it is reconciled
 * with Word. An unusable or empty ledger leaves the panel as it is. A new
 * analysis cannot be recorded before this restore ends (the repository orders
 * its writes), so it always replaces these cards, never the other way round.
 */
async function restoreReviewLedger(runtime: TaskpaneBootstrapRuntime): Promise<void> {
  try {
    const restored = await runtime.reviewLedgerRepository.restore();
    if (restored.status !== "restored" || restored.ledger.isEmpty()) {
      return;
    }
    restoreResultsPanel(restored.ledger.entries, runtime.cardRendererDeps);
  } catch (error) {
    console.warn("⚠️ [Taskpane] No se pudo restaurar la revisión guardada en el documento:", error);
  } finally {
    // After the restored cards are in place, so the pane never shows the empty home screen between.
    setTaskpaneRestoringReview(false);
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
export const handleSavePreferences = (
  runtime: TaskpaneBootstrapRuntime
): SaveTaskpanePreferencesHandler => {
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
};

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
