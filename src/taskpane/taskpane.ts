/**
 * Task-pane — Composition Root and top-level event handlers.
 *
 * Responsibilities:
 * - Instantiate all adapters, decorators, mediators, and the pipeline.
 * - Initialize after the React shell is mounted and Office confirms the host is Word.
 * - Expose top-level workflow handlers to the React shell.
 * - Register a `PipelineObserver` to relay pipeline events into presentation stores.
 *
 * React now owns shell/results rendering and UI event wiring. This module still owns
 * orchestration and publication into presentation stores/facades.
 *
 * @module taskpane
 */

/* global Office, __ADDIN_VERSION__ */

import { resetResultsPanelState, whenResultsPanelResolutionsIdle } from "./ResultsPanelStore";
import { HubAnalysisAdapter } from "../adapters/hub/HubAnalysisAdapter";
import { HubFeedbackAdapter } from "../adapters/hub/HubFeedbackAdapter";
import { HubApplyFailureDiagnosticsAdapter } from "../adapters/hub/HubApplyFailureDiagnosticsAdapter";
import { HubUserCorrectionPreferencesAdapter } from "../adapters/hub/HubUserCorrectionPreferencesAdapter";
import { ConsoleResolutionObservabilityAdapter } from "../adapters/observability/ConsoleResolutionObservabilityAdapter";
import { OfficeUserPreferencesAdapter } from "../adapters/preferences/OfficeUserPreferencesAdapter";
import { RetryAnalysisDecorator } from "../adapters/RetryAnalysisDecorator";
import { WordCustomXmlReviewLedgerAdapter } from "../adapters/word/ledger/WordCustomXmlReviewLedgerAdapter";
import { WordPendingSuggestionArtifactsAdapter } from "../adapters/word/ledger/WordPendingSuggestionArtifactsAdapter";
import { WordAdapter } from "../adapters/word/WordAdapter";
import { AnalyzeChunksHandler } from "../domain/pipeline/handlers/AnalyzeChunksHandler";
import { PreferenceGatedApplyFailureDiagnostics } from "../domain/diagnostics/PreferenceGatedApplyFailureDiagnostics";
import { ApplySuggestionsHandler } from "../domain/pipeline/handlers/ApplySuggestionsHandler";
import { CheckConnectionHandler } from "../domain/pipeline/handlers/CheckConnectionHandler";
import { ChunkTextHandler } from "../domain/pipeline/handlers/ChunkTextHandler";
import { ReadTextHandler } from "../domain/pipeline/handlers/ReadTextHandler";
import { PipelineOrchestrator } from "../domain/pipeline/PipelineOrchestrator";
import { PipelineStateMachine } from "../domain/pipeline/PipelineStateMachine";
import type {
  IFeedbackPort,
  IApplyFailureDiagnosticsPort,
  IUserCorrectionPreferencesPort,
  IUserPreferencesPort,
} from "../domain/ports";
import type { UserCorrectionPreferences } from "../domain/user-preferences/UserCorrectionPreferences.types";
import { ReviewLedgerRecordingResolver } from "../domain/review/ReviewLedgerRecordingResolver";
import { ReviewLedgerRepository } from "../domain/review/ReviewLedgerRepository";
import { ReviewSessionMediator } from "../domain/review/ReviewSessionMediator";
import { HttpClient } from "../infrastructure/http/HttpClient";
import { buildHubApiBaseUrl, readHubToken } from "../infrastructure/hub/HubConnection.helpers";
import { HUB_TOKEN_MISSING_MESSAGE } from "./taskpane.constants";
import { DEFAULT_PROFILES, MAX_RETRIES, RETRY_BASE_DELAY_MS } from "../infrastructure/config";
import { setSelectionPreviewSnapshot } from "./SelectionPreviewStore";
import type { ResultsPanelDeps } from "./SuggestionCardRenderer.types";
import type { SettingsDraft } from "./components/SettingsView";
import {
  getTaskpaneShellState,
  setTaskpaneInsertWordComments,
  setTaskpaneReportApplyFailures,
  setTaskpaneSelectedGenero,
  showTaskpaneStatus,
} from "./TaskpaneShellStore";
import {
  handleAnalyze as runTaskpaneAnalysis,
  handleCancelAnalysis as cancelTaskpaneAnalysis,
  handleRetryAnalysisQuery as retryTaskpaneAnalysisQuery,
} from "./TaskpaneAnalysisHandlers";
import type { TaskpaneAnalysisHandlersRuntime } from "./TaskpaneAnalysisHandlers.types";
import {
  bootstrapTaskpane as bootstrapTaskpaneRuntime,
  handleCleanup as cleanupTaskpaneRuntime,
  handleDisableTrackChanges as disableTrackChangesTaskpaneRuntime,
  handleLoadPreferences as loadTaskpanePreferences,
  handleSavePreferences as saveTaskpanePreferences,
  refreshCleanupVisibility,
} from "./TaskpaneBootstrap";
import type { TaskpaneBootstrapRuntime } from "./TaskpaneBootstrap.types";

// ---------------------------------------------------------------------------
// Infrastructure — built once, reused across pipeline runs
// ---------------------------------------------------------------------------

const observabilityPort = new ConsoleResolutionObservabilityAdapter();
const documentPort = new WordAdapter(undefined, observabilityPort);
const userPreferencesPort: IUserPreferencesPort = new OfficeUserPreferencesAdapter();
const hubToken = readHubToken(globalThis.document);
const hubHttpClient = new HttpClient({
  baseUrl: buildHubApiBaseUrl(globalThis.location?.origin ?? ""),
  getAuthToken: () => hubToken,
});
const userCorrectionPreferencesPort: IUserCorrectionPreferencesPort =
  new HubUserCorrectionPreferencesAdapter(hubHttpClient);
const analysisPort = new RetryAnalysisDecorator(
  new HubAnalysisAdapter(hubHttpClient),
  MAX_RETRIES,
  RETRY_BASE_DELAY_MS
);

const feedbackPort: IFeedbackPort = new HubFeedbackAdapter(hubHttpClient);
const applyFailureDiagnosticsPort: IApplyFailureDiagnosticsPort =
  new PreferenceGatedApplyFailureDiagnostics(
    new HubApplyFailureDiagnosticsAdapter(hubHttpClient, {
      // Injected by webpack's DefinePlugin; absent when the module runs under Vitest.
      addinVersion: typeof __ADDIN_VERSION__ === "string" ? __ADDIN_VERSION__ : "unknown",
      readHost: () => ({
        platform: String(Office.context.diagnostics.platform),
        version: Office.context.diagnostics.version,
      }),
    }),
    userPreferencesPort
  );
const reviewSessionMediator = new ReviewSessionMediator(documentPort, feedbackPort);
const reviewLedgerRepository = new ReviewLedgerRepository(
  new WordCustomXmlReviewLedgerAdapter(),
  new WordPendingSuggestionArtifactsAdapter()
);
const recordingResolver = new ReviewLedgerRecordingResolver(
  reviewSessionMediator,
  reviewLedgerRepository
);

const orchestrator = new PipelineOrchestrator([
  new ReadTextHandler(),
  new CheckConnectionHandler(),
  new ChunkTextHandler(),
  new AnalyzeChunksHandler(),
  new ApplySuggestionsHandler(applyFailureDiagnosticsPort),
]);

const stateMachine = new PipelineStateMachine();
const cancelState = { value: false };

/** Deps injected into the card renderer — closures over module-level ports. */
const cardRendererDeps: ResultsPanelDeps = {
  navigateToText: (target) => documentPort.navigateToText(target),
  acceptSuggestion: (s, comment) => recordingResolver.acceptSuggestion(s, comment),
  rejectSuggestion: (s, comment) => recordingResolver.rejectSuggestion(s, comment),
  discardSuggestions: (ids) => reviewLedgerRepository.discard(ids),
  reinstateSuggestions: (discarded) => reviewLedgerRepository.reinstate(discarded),
};

/** Shared runtime injected into extracted taskpane analysis handlers. */
const analysisHandlersRuntime: TaskpaneAnalysisHandlersRuntime = {
  analysisPort,
  cardRendererDeps,
  cancelState,
  documentPort,
  getSelectedGenero: () => getTaskpaneShellState().selectedGenero,
  applyFailureDiagnosticsPort,
  orchestrator,
  refreshCleanupVisibility: () => refreshCleanupVisibility(bootstrapRuntime),
  reviewLedgerRepository,
  stateMachine,
};

/** Shared runtime injected into bootstrap and settings handlers. */
const bootstrapRuntime: TaskpaneBootstrapRuntime = {
  cardRendererDeps,
  documentPort,
  onSelectionSnapshot: setSelectionPreviewSnapshot,
  reviewLedgerRepository,
  reviewSessionMediator,
  setSelectedGenero: setTaskpaneSelectedGenero,
  setReportApplyFailures: setTaskpaneReportApplyFailures,
  setInsertWordComments: setTaskpaneInsertWordComments,
  supportedAnalysisProfiles: DEFAULT_PROFILES.map((profile) => profile.id),
  userCorrectionPreferencesPort,
  userPreferencesPort,
};

// ---------------------------------------------------------------------------
// Initialization
// ---------------------------------------------------------------------------

/**
 * Initializes taskpane DOM bindings once the React shell already exists.
 * Rehydrates shell visibility from document state after the React shell mounts.
 */
export function bootstrapTaskpane(): void {
  bootstrapTaskpaneRuntime(bootstrapRuntime);
}

/**
 * Loads the user's correction-instruction preferences from the backend.
 * Used by the settings page to hydrate its draft state when it opens.
 */
export async function handleLoadPreferences(): Promise<UserCorrectionPreferences> {
  return loadTaskpanePreferences(bootstrapRuntime);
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
  return saveTaskpanePreferences(bootstrapRuntime)(draft);
}

/**
 * Whether any recorded suggestion still waits for the author. Settings asks
 * before offering to clear the review memory.
 */
export async function handleReviewMemoryHasPending(): Promise<boolean> {
  return reviewLedgerRepository.hasPendingSuggestions();
}

/** Logs and reports whether an analysis is running. */
function isAnalysisRunning(): boolean {
  if (stateMachine.isRunning) {
    console.warn("[Taskpane] Review memory not cleared: an analysis is running.");
    return true;
  }
  return false;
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
  if (isAnalysisRunning()) {
    return false;
  }
  // A resolution still queued would record its outcome into the fresh ledger.
  await whenResultsPanelResolutionsIdle();
  // An analysis that was waiting for the same queue may have started meanwhile.
  if (isAnalysisRunning()) {
    return false;
  }
  const cleared = await reviewLedgerRepository.clear();
  if (cleared) {
    resetResultsPanelState();
  }
  return cleared;
}

// ---------------------------------------------------------------------------
// Main Event Handler — Analysis Pipeline
// ---------------------------------------------------------------------------

/**
 * Handles the "Analizar y sugerir" button click.
 *
 * Creates the `PipelineContext` with injected adapters and a UI observer,
 * then delegates entirely to `PipelineOrchestrator.run()`.
 * All UI updates come back via `PipelineEventEmitter` (Observer pattern).
 */
export async function handleAnalyze(): Promise<void> {
  if (!hubToken) {
    showTaskpaneStatus(HUB_TOKEN_MISSING_MESSAGE, "error");
    return;
  }

  return runTaskpaneAnalysis(analysisHandlersRuntime);
}

// ---------------------------------------------------------------------------
// Comment Cleanup Handler
// ---------------------------------------------------------------------------

/** Cleans up resolved Stylistic comments from the active document. */
export async function handleCleanup(): Promise<void> {
  return cleanupTaskpaneRuntime(bootstrapRuntime);
}

// ---------------------------------------------------------------------------
// Disable Track Changes Handler
// ---------------------------------------------------------------------------

/** Disables Track Changes through the review-session workflow. */
export async function handleDisableTrackChanges(): Promise<void> {
  return disableTrackChangesTaskpaneRuntime(bootstrapRuntime);
}

/** Cancels every currently active backend run in the in-memory taskpane session. */
export async function handleCancelAnalysis(): Promise<void> {
  return cancelTaskpaneAnalysis(analysisHandlersRuntime);
}

/** Re-runs backend polling only for already submitted run ids. */
export async function handleRetryAnalysisQuery(): Promise<void> {
  return retryTaskpaneAnalysisQuery(analysisHandlersRuntime);
}
