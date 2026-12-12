/**
 * Task-pane — Office composition root and top-level event handlers.
 *
 * Responsibilities:
 * - Expose top-level workflow handlers to the React shell.
 * - Delegate to the runtimes that `taskpane.helpers.ts` wires (adapters, decorators,
 *   mediators and the pipeline), built once in `taskpane.constants.ts`.
 *
 * React owns shell/results rendering and UI event wiring. This module still owns
 * orchestration and publication into presentation stores/facades.
 *
 * @module taskpane
 */

import type { UserCorrectionPreferences } from "../../domain/user-preferences/UserCorrectionPreferences.types";
import { resetResultsPanelState, whenResultsPanelResolutionsIdle } from "../ResultsPanelStore";
import { showTaskpaneStatus } from "../TaskpaneShellStore";
import {
  handleAnalyze as runTaskpaneAnalysis,
  handleCancelAnalysis as cancelTaskpaneAnalysis,
  handleRetryAnalysisQuery as retryTaskpaneAnalysisQuery,
} from "../TaskpaneAnalysisHandlers";
import {
  bootstrapTaskpane as bootstrapTaskpaneRuntime,
  handleCleanup as cleanupTaskpaneRuntime,
  handleDisableTrackChanges as disableTrackChangesTaskpaneRuntime,
  handleLoadPreferences as loadTaskpanePreferences,
  handleSavePreferences as saveTaskpanePreferences,
} from "../TaskpaneBootstrap";
import type { SettingsDraft } from "../components/SettingsView";
import { HUB_TOKEN_MISSING_MESSAGE, TASKPANE_COMPOSITION } from "./taskpane.constants";
import { isAnalysisRunning } from "./taskpane.helpers";

/**
 * Initializes taskpane DOM bindings once the React shell already exists.
 * Rehydrates shell visibility from document state after the React shell mounts.
 */
export function bootstrapTaskpane(): void {
  bootstrapTaskpaneRuntime(TASKPANE_COMPOSITION.bootstrapRuntime);
}

/**
 * Loads the user's correction-instruction preferences from the backend.
 * Used by the settings page to hydrate its draft state when it opens.
 */
export async function handleLoadPreferences(): Promise<UserCorrectionPreferences> {
  return loadTaskpanePreferences(TASKPANE_COMPOSITION.bootstrapRuntime);
}

/**
 * Persists the full settings form:
 * - PUT correction instructions to the backend (most likely to fail).
 * - Persist the analysis profile and the apply-failure reporting choice in
 *   OfficeRuntime storage.
 * - Commit both into the shell store on success.
 *
 * Throws on any failure so the settings page can render an inline message.
 */
export async function handleSavePreferences(
  draft: SettingsDraft
): Promise<UserCorrectionPreferences> {
  return saveTaskpanePreferences(TASKPANE_COMPOSITION.bootstrapRuntime)(draft);
}

/**
 * Whether any recorded suggestion still waits for the author. Settings asks
 * before offering to clear the review memory.
 */
export async function handleReviewMemoryHasPending(): Promise<boolean> {
  return TASKPANE_COMPOSITION.reviewLedgerRepository.hasPendingSuggestions();
}

/**
 * Removes only the review memory (the ledger's custom XML part). Never touches
 * content controls, comments, tracked changes or the document UUID. The cards
 * on screen go with the memory they came from.
 * Resolves true when the memory was removed. Refuses while an analysis runs,
 * whose results the memory is about to record. Settings and closing the review
 * both go through here.
 */
export async function handleClearReviewMemory(): Promise<boolean> {
  const { reviewLedgerRepository, stateMachine } = TASKPANE_COMPOSITION;
  if (isAnalysisRunning(stateMachine)) {
    return false;
  }
  // A resolution still queued would record its outcome into the fresh ledger.
  await whenResultsPanelResolutionsIdle();
  // An analysis that was waiting for the same queue may have started meanwhile.
  if (isAnalysisRunning(stateMachine)) {
    return false;
  }
  const cleared = await reviewLedgerRepository.clear();
  if (cleared) {
    resetResultsPanelState();
  }
  return cleared;
}

/**
 * Handles the "Analizar y sugerir" button click.
 *
 * Creates the `PipelineContext` with injected adapters and a UI observer,
 * then delegates entirely to `PipelineOrchestrator.run()`.
 * All UI updates come back via `PipelineEventEmitter` (Observer pattern).
 */
export async function handleAnalyze(): Promise<void> {
  if (!TASKPANE_COMPOSITION.hubToken) {
    showTaskpaneStatus(HUB_TOKEN_MISSING_MESSAGE, "error");
    return;
  }

  return runTaskpaneAnalysis(TASKPANE_COMPOSITION.analysisHandlersRuntime);
}

/** Cleans up resolved Stylistic comments from the active document. */
export async function handleCleanup(): Promise<void> {
  return cleanupTaskpaneRuntime(TASKPANE_COMPOSITION.bootstrapRuntime);
}

/** Disables Track Changes through the review-session workflow. */
export async function handleDisableTrackChanges(): Promise<void> {
  return disableTrackChangesTaskpaneRuntime(TASKPANE_COMPOSITION.bootstrapRuntime);
}

/** Cancels every currently active backend run in the in-memory taskpane session. */
export async function handleCancelAnalysis(): Promise<void> {
  return cancelTaskpaneAnalysis(TASKPANE_COMPOSITION.analysisHandlersRuntime);
}

/** Re-runs backend polling only for already submitted run ids. */
export async function handleRetryAnalysisQuery(): Promise<void> {
  return retryTaskpaneAnalysisQuery(TASKPANE_COMPOSITION.analysisHandlersRuntime);
}
