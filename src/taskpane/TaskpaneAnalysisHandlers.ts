import { applyAnalysisSuggestions } from "../domain/addressing/applyAnalysisSuggestions";
import type { DocumentSnapshot } from "../domain/addressing/DocumentSnapshot.types";
import type { ApplySuggestionsResult } from "../domain/DocumentApplication.types";
import type { ReviewLedger } from "../domain/review/ReviewLedger";
import { reportApplyFailures } from "../domain/diagnostics/reportApplyFailures";
import type { PipelineContext } from "../domain/pipeline/PipelineContext";
import type { PipelineObserver } from "../domain/pipeline/PipelineEvents.types";
import { PipelineEventEmitter } from "../domain/pipeline/PipelineEvents";
import { DEFAULT_MAX_CHUNK_SIZE, POLL_INTERVAL_MS } from "../infrastructure/config";
import { selectHasSettledCards } from "./ResultsPanelFilters";
import {
  getResultsPanelState,
  hideResultsPanel,
  queueResultsPanelWordTask,
  restoreResultsPanel,
  revealResultsPanel,
  showResultsPanelToast,
  whenResultsPanelResolutionsIdle,
} from "./ResultsPanelStore";
import { NEW_REVIEW_NOTICE } from "./ResultsPanelStore.constants";
import { buildApplyStatusMessage, renderResultsPanel } from "./SuggestionCardRenderer";
import type {
  PublishedAnalysis,
  TaskpaneAnalysisHandlersRuntime,
} from "./TaskpaneAnalysisHandlers.types";
import {
  clearTaskpaneAsyncAnalysisSession,
  getTaskpaneAsyncAnalysisSessionState,
  setTaskpaneAsyncAnalysisCanceling,
  setTaskpaneAsyncAnalysisSnapshot,
  startTaskpaneAsyncAnalysisSession,
} from "./TaskpaneAsyncAnalysisSession";
import {
  clearTaskpaneAnalysisError,
  clearTaskpaneProgress,
  getTaskpaneShellState,
  hideTaskpaneProgress,
  setTaskpaneAnalyzeLoading,
  setTaskpaneReviewClosed,
  showTaskpaneAnalysisError,
  showTaskpaneStatus,
  syncTaskpaneAsyncAnalysisProgressSession,
  updateTaskpaneProgress,
} from "./TaskpaneShellStore";
import type { TaskpaneAnalysisRetryKind } from "./TaskpaneShellStore.types";
import { toTaskpaneUserMessage } from "./TaskpaneError.helpers";
import {
  collectAnalysisSuggestions,
  describeAnalysisFailures,
  describeNoSuggestionsReason,
} from "../domain/analysis/Analysis.helpers";
import type { AnalysisSessionSnapshot, AnalysisSnapshot } from "../domain/analysis/Analysis.types";
import { AnalysisPoller } from "../domain/analysis/AnalysisPoller";
import type { AnalysisPollOutcome } from "../domain/analysis/AnalysisPoller.types";

let isWaitingForQueuedResolutions = false;

/**
 * The paragraphs read for the analysis that can still be queried again. Its
 * suggestions are addressed against it when the retried query brings them.
 */
let retryableSnapshot: DocumentSnapshot | undefined;

/** Reports the retry's not-found failures without blocking the results surface. */
function reportRetriedApplyFailures(
  runtime: TaskpaneAnalysisHandlersRuntime,
  applyResult: ApplySuggestionsResult
): void {
  void runtime.documentPort.getDocumentUuid().then(
    (documentId) =>
      reportApplyFailures(
        runtime.applyFailureDiagnosticsPort,
        documentId,
        applyResult.failedSuggestions
      ),
    () => undefined
  );
}

/**
 * Records the analysis in the review ledger. Resolves with the ledger to show,
 * or `null` when nothing was recorded (no analysis id, or the stored ledger
 * cannot be used); the ledger never makes the analysis fail.
 */
async function recordAnalysisInLedger(
  runtime: TaskpaneAnalysisHandlersRuntime,
  analysis: PublishedAnalysis
): Promise<ReviewLedger | null> {
  if (!analysis.analysisId) {
    return null;
  }

  try {
    return await runtime.reviewLedgerRepository.recordAnalysis({
      analysisId: analysis.analysisId,
      isSelection: analysis.isSelection,
      recordedAt: new Date().toISOString(),
      suggestions: analysis.suggestions,
      failures: analysis.applyResult.failedSuggestions,
    });
  } catch (error) {
    console.error("[Taskpane] No se pudo registrar el análisis en la memoria de revisión:", error);
    return null;
  }
}

/**
 * Shows the cards of a finished analysis. When the review ledger took it, the
 * list also carries the still-pending suggestions of earlier analyses; otherwise
 * it shows the new suggestions only, as before the ledger existed.
 */
async function publishAnalysisResults(
  runtime: TaskpaneAnalysisHandlersRuntime,
  analysis: PublishedAnalysis
): Promise<void> {
  try {
    // Recording drops the earlier review's processed and not-applied entries; the
    // cards still on screen are that review, read before the panel is replaced.
    const dropsSettledCards = selectHasSettledCards(getResultsPanelState().cards);
    const ledger = await recordAnalysisInLedger(runtime, analysis);

    if (ledger) {
      restoreResultsPanel(ledger.entries, runtime.cardRendererDeps, {
        chunkErrors: analysis.chunkErrors,
        disableTrackChangesCtaVisible:
          analysis.applyResult.documentState === "ready-to-disable-track-changes",
      });
      if (dropsSettledCards) {
        // After the restore: replacing the panel clears any toast.
        showResultsPanelToast(NEW_REVIEW_NOTICE);
      }
    } else {
      renderResultsPanel(
        analysis.suggestions,
        analysis.applyResult,
        analysis.chunkErrors,
        analysis.isSelection,
        runtime.cardRendererDeps
      );
    }
  } finally {
    // Even when showing the results fails, the applied suggestions get their comments.
    queuePendingComments(runtime, analysis.applyResult.pendingComments);
  }
}

/**
 * Inserts the apply batch's comments only now that the results are on screen:
 * Word lays comments out in the background and the next host read waits for
 * it. The insertion goes first in the resolution queue, so a click on a card
 * waits for it instead of resolving a suggestion whose comment is not there yet.
 * Nothing is inserted while the user has Word comments turned off: the cards and
 * the review memory carry the same text.
 */
function queuePendingComments(
  runtime: TaskpaneAnalysisHandlersRuntime,
  comments: ApplySuggestionsResult["pendingComments"]
): void {
  if (comments.length === 0 || !getTaskpaneShellState().insertWordComments) {
    return;
  }
  queueResultsPanelWordTask(() => runtime.documentPort.insertPendingComments(comments)).catch(
    (error: unknown) => {
      console.warn(
        `⚠️ [Taskpane] comment insertion failed for ${comments.length} suggestion(s)`,
        error
      );
    }
  );
}

/** Applies the suggestions a retry query recovered and republishes the results surface. */
async function applyRetriedSuggestions(
  runtime: TaskpaneAnalysisHandlersRuntime,
  snapshot: AnalysisSnapshot,
  isSelection: boolean
): Promise<void> {
  if (!retryableSnapshot) {
    throw new Error("A retried analysis has no paragraph snapshot to address its suggestions.");
  }
  const recoveredSuggestions = collectAnalysisSuggestions(snapshot);
  const applyResult = await applyAnalysisSuggestions(
    runtime.documentPort,
    retryableSnapshot,
    recoveredSuggestions
  );
  reportRetriedApplyFailures(runtime, applyResult);
  clearTaskpaneAnalysisError();
  await publishAnalysisResults(runtime, {
    analysisId: snapshot.analysisId,
    suggestions: recoveredSuggestions,
    applyResult,
    chunkErrors: describeAnalysisFailures(snapshot),
    isSelection,
  });
  showTaskpaneStatus(
    buildApplyStatusMessage(applyResult, isSelection),
    applyResult.successCount > 0 ? "success" : "error"
  );
  void runtime.refreshCleanupVisibility();
}

/** Maps pipeline abort reasons to the retry affordance the taskpane should expose. */
function getAbortRetryKind(ctx: PipelineContext): TaskpaneAnalysisRetryKind | undefined {
  if (ctx.retryableAnalysisId) {
    return "retry-query";
  }

  if ((ctx.chunkErrors?.length ?? 0) > 0 || ctx.backendUnavailable) {
    return "full-retry";
  }

  return undefined;
}

/** Publishes pipeline-owned analysis references into the taskpane session store. */
function publishAsyncSessionSnapshot(snapshot: AnalysisSessionSnapshot): void {
  setTaskpaneAsyncAnalysisSnapshot(snapshot);
  syncTaskpaneAsyncAnalysisProgressSession();
}

/** Reads the pipeline's analysis references into the frontend async-session shape. */
function readAsyncRunSessionSnapshot(ctx: PipelineContext): AnalysisSessionSnapshot {
  return {
    isSelection: ctx.isSelection ?? false,
    activeAnalysisId: ctx.activeAnalysisId ?? null,
    retryableAnalysisId: ctx.retryableAnalysisId ?? null,
  };
}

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

/** Reads a retryable analysis again and waits for it to finish, without starting a new one. */
async function queryRetryableAnalysis(
  runtime: TaskpaneAnalysisHandlersRuntime,
  analysisId: string
): Promise<AnalysisPollOutcome> {
  let snapshot: AnalysisSnapshot;
  try {
    snapshot = await runtime.analysisPort.getAnalysis(analysisId);
  } catch (error) {
    return { kind: "poll-failed", message: toTaskpaneUserMessage(error) };
  }

  return new AnalysisPoller(runtime.analysisPort, POLL_INTERVAL_MS).waitUntilFinished(snapshot, {
    shouldCancel: () => runtime.cancelState.value,
  });
}

/** Publishes a retry query that failed locally again, keeping the retry affordance. */
function showRetryQueryFailedAgain(
  isSelection: boolean,
  analysisId: string,
  message: string
): void {
  publishAsyncSessionSnapshot({
    isSelection,
    activeAnalysisId: null,
    retryableAnalysisId: analysisId,
  });
  clearTaskpaneProgress();
  const reason = `La consulta volvió a fallar localmente: ${message}. Puedes reintentar otra vez.`;
  showTaskpaneAnalysisError(reason, "retry-query");
  showTaskpaneStatus(reason, "error");
}

/** Re-runs only backend polling for the analysis whose polling failed locally. */
export async function handleRetryAnalysisQuery(
  runtime: TaskpaneAnalysisHandlersRuntime
): Promise<void> {
  const session = getTaskpaneAsyncAnalysisSessionState();
  const analysisId = session.retryableAnalysisId;
  if (analysisId === null || isWaitingForQueuedResolutions) {
    return;
  }

  clearTaskpaneAnalysisError();
  setTaskpaneAnalyzeLoading(true);
  // Queued Accept/Reject clicks reach Word before the new analysis does. The
  // flag covers this wait; once it ends, the state machine starts running
  // synchronously, before the next await.
  runtime.cancelState.value = false;
  isWaitingForQueuedResolutions = true;
  try {
    await whenResultsPanelResolutionsIdle();
  } finally {
    isWaitingForQueuedResolutions = false;
  }
  publishAsyncSessionSnapshot({
    isSelection: session.isSelection,
    activeAnalysisId: analysisId,
    retryableAnalysisId: null,
  });
  updateTaskpaneProgress(0, 1, "Reintentando consulta del backend...");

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
  if (runtime.stateMachine.isRunning || isWaitingForQueuedResolutions) {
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
  isWaitingForQueuedResolutions = true;
  try {
    await whenResultsPanelResolutionsIdle();
  } finally {
    isWaitingForQueuedResolutions = false;
  }
  startTaskpaneAsyncAnalysisSession();
  syncTaskpaneAsyncAnalysisProgressSession();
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
      updateTaskpaneProgress(0, 1, message);
    },
    onProgress(current, total, message) {
      updateTaskpaneProgress(current, total, message);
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
      });
      void runtime.refreshCleanupVisibility();
      showTaskpaneStatus(
        buildApplyStatusMessage(result, isSelection),
        result.successCount > 0 ? "success" : "error"
      );
    },
  };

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
    retryableSnapshot = ctx.retryableAnalysisId ? ctx.snapshot : undefined;
    runtime.stateMachine.reset();
    runtime.cancelState.value = false;
    setTaskpaneAnalyzeLoading(false);
    emitter.clear();
  }
}
