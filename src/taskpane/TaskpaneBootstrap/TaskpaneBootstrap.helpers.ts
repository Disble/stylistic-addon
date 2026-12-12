import { isApplyFailureReportingEnabled } from "../../domain/diagnostics/PreferenceGatedApplyFailureDiagnostics";
import type { AnalysisProfileId } from "../../domain/Profile.types";
import { restoreResultsPanel } from "../ResultsPanelStore";
import {
  setTaskpaneDisableTrackChangesCtaVisible,
  setTaskpaneRestoringReview,
} from "../TaskpaneShellStore";
import type { TaskpaneBootstrapRuntime } from "./TaskpaneBootstrap.types";

/** Narrows persisted storage values to supported analysis-profile identifiers. */
function isSupportedAnalysisProfile(
  value: string,
  supportedAnalysisProfiles: readonly AnalysisProfileId[]
): value is AnalysisProfileId {
  return supportedAnalysisProfiles.includes(value as AnalysisProfileId);
}

/** Loads the user's persisted analysis profile into the shell store. */
export async function bootstrapAnalysisProfile(runtime: TaskpaneBootstrapRuntime): Promise<void> {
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
export async function bootstrapApplyFailureReporting(
  runtime: TaskpaneBootstrapRuntime
): Promise<void> {
  try {
    const stored = await runtime.userPreferencesPort.getApplyFailureReporting();
    runtime.setReportApplyFailures(isApplyFailureReportingEnabled(stored));
  } catch (error) {
    console.warn("⚠️ [Taskpane] No se pudo restaurar el envío de fallos al hub:", error);
  }
}

/** Hydrates the Word comments choice; on unless the user turned it off. */
export async function bootstrapWordComments(runtime: TaskpaneBootstrapRuntime): Promise<void> {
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

/** Rehydrates Track Changes CTA visibility from the review-session mediator. */
export async function refreshTrackChangesCtaVisibility(
  runtime: TaskpaneBootstrapRuntime
): Promise<void> {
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
export async function restoreReviewLedger(runtime: TaskpaneBootstrapRuntime): Promise<void> {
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
