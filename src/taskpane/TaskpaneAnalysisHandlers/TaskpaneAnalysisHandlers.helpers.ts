import { ANALYSIS_HANDLERS_STATE } from "./TaskpaneAnalysisHandlers.constants";
import { applyAnalysisSuggestions } from "../../domain/addressing/applyAnalysisSuggestions";
import type { ApplySuggestionsResult } from "../../domain/DocumentApplication.types";
import type { ReviewLedger } from "../../domain/review/ReviewLedger";
import { reportApplyFailures } from "../../domain/diagnostics/reportApplyFailures";
import type { PipelineContext } from "../../domain/pipeline/PipelineContext";
import type { PipelineObserver } from "../../domain/pipeline/PipelineEvents";
import { POLL_INTERVAL_MS } from "../../infrastructure/config";
import { selectHasSettledCards } from "../ResultsPanelFilters";
import {
  getResultsPanelState,
  queueResultsPanelWordTask,
  restoreResultsPanel,
  showResultsPanelStrip,
  showResultsPanelToast,
  NEW_REVIEW_NOTICE,
} from "../ResultsPanelStore";
import { buildApplyStatusMessage, renderResultsPanel } from "../SuggestionCardRenderer";
import type {
  PublishedAnalysis,
  TaskpaneAnalysisHandlersRuntime,
} from "./TaskpaneAnalysisHandlers.types";
import { setTaskpaneAsyncAnalysisSnapshot } from "../TaskpaneAsyncAnalysisSession";
import {
  clearTaskpaneAnalysisError,
  clearTaskpaneProgress,
  getTaskpaneShellState,
  recordTaskpaneAnalysisView,
  recordTaskpaneDocumentTitle,
  recordTaskpaneSuggestionMarking,
  recordTaskpaneWaitingPhase,
  showTaskpaneAnalysisError,
  showTaskpaneStatus,
  syncTaskpaneAsyncAnalysisProgressSession,
} from "../TaskpaneShellStore";
import type { TaskpaneAnalysisRetryKind } from "../TaskpaneShellStore";
import { toTaskpaneUserMessage } from "../TaskpaneError";
import {
  collectAnalysisSuggestions,
  describeAnalysisFailures,
} from "../../domain/analysis/Analysis.helpers";
import type {
  AnalysisSessionSnapshot,
  AnalysisSnapshot,
} from "../../domain/analysis/Analysis.types";
import { AnalysisPoller } from "../../domain/analysis/AnalysisPoller";
import type { AnalysisPollOutcome } from "../../domain/analysis/AnalysisPoller";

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
export async function publishAnalysisResults(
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
    if (analysis.applyResult.successCount > 0) {
      // After the render or restore: replacing the panel clears any strip.
      showResultsPanelStrip(analysis.applyResult.successCount, analysis.profile);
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
export function queuePendingComments(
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
export async function applyRetriedSuggestions(
  runtime: TaskpaneAnalysisHandlersRuntime,
  snapshot: AnalysisSnapshot,
  isSelection: boolean
): Promise<void> {
  if (!ANALYSIS_HANDLERS_STATE.retryableSnapshot) {
    throw new Error("A retried analysis has no paragraph snapshot to address its suggestions.");
  }
  const recoveredSuggestions = collectAnalysisSuggestions(snapshot);
  const applyResult = await applyAnalysisSuggestions(
    runtime.documentPort,
    ANALYSIS_HANDLERS_STATE.retryableSnapshot,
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
    profile: snapshot.profile,
  });
  showTaskpaneStatus(
    buildApplyStatusMessage(applyResult, isSelection),
    applyResult.successCount > 0 ? "success" : "error"
  );
  void runtime.refreshCleanupVisibility();
}

/** Maps pipeline abort reasons to the retry affordance the taskpane should expose. */
export function getAbortRetryKind(ctx: PipelineContext): TaskpaneAnalysisRetryKind | undefined {
  if (ctx.retryableAnalysisId) {
    return "retry-query";
  }

  if ((ctx.chunkErrors?.length ?? 0) > 0 || ctx.backendUnavailable) {
    return "full-retry";
  }

  return undefined;
}

/** Publishes pipeline-owned analysis references into the taskpane session store. */
export function publishAsyncSessionSnapshot(snapshot: AnalysisSessionSnapshot): void {
  setTaskpaneAsyncAnalysisSnapshot(snapshot);
  syncTaskpaneAsyncAnalysisProgressSession();
}

/** Reads the pipeline's analysis references into the frontend async-session shape. */
export function readAsyncRunSessionSnapshot(ctx: PipelineContext): AnalysisSessionSnapshot {
  return {
    isSelection: ctx.isSelection ?? false,
    activeAnalysisId: ctx.activeAnalysisId ?? null,
    retryableAnalysisId: ctx.retryableAnalysisId ?? null,
  };
}

/** Reads a retryable analysis again and waits for it to finish, without starting a new one. */
export async function queryRetryableAnalysis(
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
export function showRetryQueryFailedAgain(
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

/**
 * Builds the observer that keeps the waiting screen's state current: what the
 * hub reports while it is polled, when Word starts applying, and which
 * suggestion Word is marking. It listens on the same emitter as the progress
 * observer, so the screen has no event path of its own.
 */
export function createAnalysisWaitingObserver(): PipelineObserver {
  return {
    onPhaseStart: recordTaskpaneWaitingPhase,
    onAnalysisProgress: recordTaskpaneAnalysisView,
    onDocumentTitle: recordTaskpaneDocumentTitle,
    onSuggestionMarking: recordTaskpaneSuggestionMarking,
  };
}
