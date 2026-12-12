/* global Office, __ADDIN_VERSION__ */

import { ConsoleResolutionObservabilityAdapter } from "../../adapters/observability/ConsoleResolutionObservabilityAdapter";
import { HubAnalysisAdapter } from "../../adapters/hub/HubAnalysisAdapter";
import { HubApplyFailureDiagnosticsAdapter } from "../../adapters/hub/HubApplyFailureDiagnosticsAdapter";
import { HubFeedbackAdapter } from "../../adapters/hub/HubFeedbackAdapter";
import { HubUserCorrectionPreferencesAdapter } from "../../adapters/hub/HubUserCorrectionPreferencesAdapter";
import { OfficeUserPreferencesAdapter } from "../../adapters/preferences/OfficeUserPreferencesAdapter";
import { RetryAnalysisDecorator } from "../../adapters/RetryAnalysisDecorator";
import { WordCustomXmlReviewLedgerAdapter } from "../../adapters/word/ledger/WordCustomXmlReviewLedgerAdapter";
import { WordPendingSuggestionArtifactsAdapter } from "../../adapters/word/ledger/WordPendingSuggestionArtifactsAdapter";
import { WordAdapter } from "../../adapters/word/WordAdapter";
import { PreferenceGatedApplyFailureDiagnostics } from "../../domain/diagnostics/PreferenceGatedApplyFailureDiagnostics";
import { AnalyzeChunksHandler } from "../../domain/pipeline/handlers/AnalyzeChunksHandler";
import { ApplySuggestionsHandler } from "../../domain/pipeline/handlers/ApplySuggestionsHandler";
import { CheckConnectionHandler } from "../../domain/pipeline/handlers/CheckConnectionHandler";
import { ChunkTextHandler } from "../../domain/pipeline/handlers/ChunkTextHandler";
import { ReadTextHandler } from "../../domain/pipeline/handlers/ReadTextHandler";
import { PipelineOrchestrator } from "../../domain/pipeline/PipelineOrchestrator";
import { PipelineStateMachine } from "../../domain/pipeline/PipelineStateMachine";
import type {
  IFeedbackPort,
  IApplyFailureDiagnosticsPort,
  IUserCorrectionPreferencesPort,
  IUserPreferencesPort,
} from "../../domain/ports";
import { ReviewLedgerRecordingResolver } from "../../domain/review/ReviewLedgerRecordingResolver";
import { ReviewLedgerRepository } from "../../domain/review/ReviewLedgerRepository";
import { ReviewSessionMediator } from "../../domain/review/ReviewSessionMediator";
import {
  DEFAULT_PROFILES,
  MAX_RETRIES,
  POLL_INTERVAL_MS,
  RETRY_BASE_DELAY_MS,
} from "../../infrastructure/config";
import { buildHubApiBaseUrl, readHubToken } from "../../infrastructure/hub/HubConnection.helpers";
import { HttpClient } from "../../infrastructure/http/HttpClient";
import { setSelectionPreviewSnapshot } from "../SelectionPreviewStore";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import {
  getTaskpaneShellState,
  setTaskpaneInsertWordComments,
  setTaskpaneReportApplyFailures,
  setTaskpaneSelectedGenero,
} from "../TaskpaneShellStore";
import type { TaskpaneAnalysisHandlersRuntime } from "../TaskpaneAnalysisHandlers";
import { refreshCleanupVisibility } from "../TaskpaneBootstrap";
import type { TaskpaneBootstrapRuntime } from "../TaskpaneBootstrap";
import type { TaskpaneComposition } from "./taskpane.types";

/**
 * Builds the composition root of the taskpane: every adapter, decorator, mediator and the
 * pipeline, wired once and shared by the handlers that the React shell triggers.
 * @returns The hub token, review repository, state machine and the two handler runtimes.
 */
export function createTaskpaneComposition(): TaskpaneComposition {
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
    new AnalyzeChunksHandler(POLL_INTERVAL_MS),
    new ApplySuggestionsHandler(applyFailureDiagnosticsPort),
  ]);

  const stateMachine = new PipelineStateMachine();
  const cancelState = { value: false };

  // Deps injected into the card renderer: closures over the ports above.
  const cardRendererDeps: ResultsPanelDeps = {
    navigateToText: (target) => documentPort.navigateToText(target),
    acceptSuggestion: (s, comment) => recordingResolver.acceptSuggestion(s, comment),
    rejectSuggestion: (s, comment) => recordingResolver.rejectSuggestion(s, comment),
    discardSuggestions: (ids) => reviewLedgerRepository.discard(ids),
    reinstateSuggestions: (discarded) => reviewLedgerRepository.reinstate(discarded),
  };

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

  return {
    analysisHandlersRuntime,
    bootstrapRuntime,
    hubToken,
    reviewLedgerRepository,
    stateMachine,
  };
}

/**
 * Logs and reports whether an analysis is running.
 * @param stateMachine Pipeline state machine that knows whether a run is in flight.
 * @returns True when an analysis is running and the review memory must not be cleared.
 */
export function isAnalysisRunning(stateMachine: PipelineStateMachine): boolean {
  if (stateMachine.isRunning) {
    console.warn("[Taskpane] Review memory not cleared: an analysis is running.");
    return true;
  }
  return false;
}
