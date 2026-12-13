import {
  publishAnalysisResults,
  queuePendingComments,
  applyRetriedSuggestions,
  createAnalysisWaitingObserver,
  getAbortRetryKind,
  publishAsyncSessionSnapshot,
  readAsyncRunSessionSnapshot,
  queryRetryableAnalysis,
  showRetryQueryFailedAgain,
} from "./TaskpaneAnalysisHandlers.helpers";
import { ANALYSIS_HANDLERS_STATE } from "./TaskpaneAnalysisHandlers.constants";
import type { PipelineContext } from "../../domain/pipeline/PipelineContext";
import type { PipelineObserver } from "../../domain/pipeline/PipelineEvents";
import { PipelineEventEmitter } from "../../domain/pipeline/PipelineEvents";
import { DEFAULT_MAX_CHUNK_SIZE } from "../../infrastructure/config";
import {
  hideResultsPanel,
  revealResultsPanel,
  whenResultsPanelResolutionsIdle,
} from "../ResultsPanelStore";
import { buildApplyStatusMessage } from "../SuggestionCardRenderer";
import type { TaskpaneAnalysisHandlersRuntime } from "./TaskpaneAnalysisHandlers.types";
import {
  clearTaskpaneAsyncAnalysisSession,
  getTaskpaneAsyncAnalysisSessionState,
  setTaskpaneAsyncAnalysisCanceling,
  startTaskpaneAsyncAnalysisSession,
} from "../TaskpaneAsyncAnalysisSession";
import {
  clearTaskpaneAnalysisError,
  beginTaskpaneAnalysisWaiting,
  clearTaskpaneProgress,
  getTaskpaneShellState,
  hideTaskpaneProgress,
  setTaskpaneAnalyzeLoading,
  setTaskpaneReviewClosed,
  showTaskpaneAnalysisError,
  showTaskpaneStatus,
  syncTaskpaneAsyncAnalysisProgressSession,
  updateTaskpaneProgress,
} from "../TaskpaneShellStore";
import { toTaskpaneUserMessage } from "../TaskpaneError";
import {
  collectAnalysisSuggestions,
  describeAnalysisFailures,
  describeNoSuggestionsReason,
} from "../../domain/analysis/Analysis.helpers";

/** Cancels the analysis currently tracked by the taskpane progress session. */
export async function handleCancelAnalysis(
  runtime: TaskpaneAnalysisHandlersRuntime
): Promise<void> {
  const session = getTaskpaneAsyncAnalysisSessionState();
  if (session.activeAnalysisId === null) {
    return;
  }

  clearTaskpaneAnalysisError();
  setTaskpaneAsyncAnalysisCanceling();
  runtime.cancelState.value = true;
  syncTaskpaneAsyncAnalysisProgressSession();

  let cancelError: string | undefined;
  try {
    await runtime.analysisPort.cancelAnalysis(session.activeAnalysisId);
  } catch (error) {
    cancelError = toTaskpaneUserMessage(error);
  }

  clearTaskpaneAsyncAnalysisSession();
  syncTaskpaneAsyncAnalysisProgressSession();
  hideTaskpaneProgress();
  setTaskpaneAnalyzeLoading(false);
  runtime.stateMachine.reset();

  if (cancelError) {
    showTaskpaneStatus(`No se pudo cancelar el análisis: ${cancelError}`, "error");
    return;
  }

  showTaskpaneStatus("Análisis cancelado en backend.", "success");
  revealResultsPanel();
}

/** Re-runs only backend polling for the analysis whose polling failed locally. */
export async function handleRetryAnalysisQuery(
  runtime: TaskpaneAnalysisHandlersRuntime
): Promise<void> {
  const session = getTaskpaneAsyncAnalysisSessionState();
  const analysisId = session.retryableAnalysisId;
  if (analysisId === null || ANALYSIS_HANDLERS_STATE.isWaitingForQueuedResolutions) {
    return;
  }

  clearTaskpaneAnalysisError();
  setTaskpaneAnalyzeLoading(true);
  // Queued Accept/Reject clicks reach Word before the new analysis does. The
  // flag covers this wait; once it ends, the state machine starts running
  // synchronously, before the next await.
  runtime.cancelState.value = false;
  ANALYSIS_HANDLERS_STATE.isWaitingForQueuedResolutions = true;
  try {
    await whenResultsPanelResolutionsIdle();
  } finally {
    ANALYSIS_HANDLERS_STATE.isWaitingForQueuedResolutions = false;
  }
  publishAsyncSessionSnapshot({
    isSelection: session.isSelection,
    activeAnalysisId: analysisId,
    retryableAnalysisId: null,
  });
  beginTaskpaneAnalysisWaiting();
  updateTaskpaneProgress("Reintentando consulta del backend...");

  const outcome = await queryRetryableAnalysis(runtime, analysisId);
  setTaskpaneAnalyzeLoading(false);

  if (outcome.kind === "poll-failed") {
    showRetryQueryFailedAgain(session.isSelection, analysisId, outcome.message);
    return;
  }

  clearTaskpaneAsyncAnalysisSession();
  syncTaskpaneAsyncAnalysisProgressSession();
  hideTaskpaneProgress();

  if (outcome.kind === "canceled-locally" || outcome.snapshot.status === "canceled") {
    showTaskpaneStatus("Análisis cancelado por el usuario.", "success");
    revealResultsPanel();
    return;
  }

  if (collectAnalysisSuggestions(outcome.snapshot).length > 0) {
    await applyRetriedSuggestions(runtime, outcome.snapshot, session.isSelection);
    return;
  }

  const failures = describeAnalysisFailures(outcome.snapshot);
  const reason = describeNoSuggestionsReason(failures);
  if (failures.length > 0) {
    clearTaskpaneProgress();
    showTaskpaneAnalysisError(reason, "full-retry");
    showTaskpaneStatus(reason, "error");
    revealResultsPanel();
    return;
  }

  showTaskpaneStatus(reason, "success");
  revealResultsPanel();
}

/** Runs the main analysis pipeline and republishes state through the taskpane stores. */
export async function handleAnalyze(runtime: TaskpaneAnalysisHandlersRuntime): Promise<void> {
  if (runtime.stateMachine.isRunning || ANALYSIS_HANDLERS_STATE.isWaitingForQueuedResolutions) {
    console.warn("⚠️ [Taskpane] Pipeline ya en ejecución — ignorando click");
    return;
  }

  clearTaskpaneAnalysisError();
  setTaskpaneReviewClosed(false);
  setTaskpaneAnalyzeLoading(true);
  // Queued Accept/Reject clicks reach Word before the new analysis does. The
  // flag covers this wait; once it ends, the state machine starts running
  // synchronously, before the next await.
  runtime.cancelState.value = false;
  ANALYSIS_HANDLERS_STATE.isWaitingForQueuedResolutions = true;
  try {
    await whenResultsPanelResolutionsIdle();
  } finally {
    ANALYSIS_HANDLERS_STATE.isWaitingForQueuedResolutions = false;
  }
  startTaskpaneAsyncAnalysisSession();
  syncTaskpaneAsyncAnalysisProgressSession();
  beginTaskpaneAnalysisWaiting();
  hideResultsPanel();

  const emitter = new PipelineEventEmitter();
  const ctx: PipelineContext = {
    documentPort: runtime.documentPort,
    analysisPort: runtime.analysisPort,
    emitter,
    genero: runtime.getSelectedGenero(),
    maxChunkSize: DEFAULT_MAX_CHUNK_SIZE,
    shouldCancelAnalysis: () => runtime.cancelState.value,
  };

  let resultsPublished: Promise<void> | undefined;

  const uiObserver: PipelineObserver = {
    onPhaseStart(_phase, message) {
      updateTaskpaneProgress(message);
    },
    onProgress(_current, _total, message) {
      updateTaskpaneProgress(message);
      publishAsyncSessionSnapshot(readAsyncRunSessionSnapshot(ctx));
    },
    onAbort(reason) {
      publishAsyncSessionSnapshot(readAsyncRunSessionSnapshot(ctx));
      clearTaskpaneProgress();

      const retryKind = getAbortRetryKind(ctx);
      if (retryKind) {
        showTaskpaneAnalysisError(reason, retryKind);
      } else {
        clearTaskpaneAnalysisError();
      }
      // A query retry is offered on the error screen, which the cards would cover.
      if (retryKind !== "retry-query") {
        revealResultsPanel();
      }

      const hasAbortError = Boolean(retryKind) || (ctx.chunkErrors?.length ?? 0) > 0;
      const statusType: "success" | "error" = hasAbortError ? "error" : "success";

      showTaskpaneStatus(reason, statusType);
    },
    onComplete(suggestions, result, chunkErrors, isSelection) {
      publishAsyncSessionSnapshot(readAsyncRunSessionSnapshot(ctx));
      hideTaskpaneProgress();
      clearTaskpaneAnalysisError();
      resultsPublished = publishAnalysisResults(runtime, {
        analysisId: ctx.completedAnalysisId,
        suggestions,
        applyResult: result,
        chunkErrors,
        isSelection,
        profile: getTaskpaneShellState().waiting.analysis?.profile,
      });
      void runtime.refreshCleanupVisibility();
      showTaskpaneStatus(
        buildApplyStatusMessage(result, isSelection),
        result.successCount > 0 ? "success" : "error"
      );
    },
  };

  emitter.subscribe(createAnalysisWaitingObserver());
  emitter.subscribe(uiObserver);
  runtime.stateMachine.transition("reading");

  try {
    console.log("🚀 [Taskpane] Pipeline iniciado");
    await runtime.orchestrator.run(ctx);
    await resultsPublished;
    console.log(`✅ [Taskpane] Pipeline completado. Abortado: ${ctx.aborted ?? false}`);
  } catch (error) {
    console.error("💥 [Taskpane] Error no capturado en pipeline:", error);
    clearTaskpaneProgress();
    const message = toTaskpaneUserMessage(error);
    showTaskpaneAnalysisError(message, "full-retry");
    showTaskpaneStatus(message, "error");
    revealResultsPanel();
  } finally {
    if (!resultsPublished && ctx.result) {
      // Apply ran but the results were never shown: its suggestions still need their comments.
      queuePendingComments(runtime, ctx.result.pendingComments);
    }
    publishAsyncSessionSnapshot(readAsyncRunSessionSnapshot(ctx));
    ANALYSIS_HANDLERS_STATE.retryableSnapshot = ctx.retryableAnalysisId ? ctx.snapshot : undefined;
    runtime.stateMachine.reset();
    runtime.cancelState.value = false;
    setTaskpaneAnalyzeLoading(false);
    emitter.clear();
  }
}
