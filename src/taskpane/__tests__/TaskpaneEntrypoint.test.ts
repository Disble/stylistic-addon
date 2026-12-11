import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { DocumentSnapshot } from "../../domain/addressing/DocumentSnapshot.types";
import {
  DEFAULT_MAX_CHUNK_SIZE,
  MAX_RETRIES,
  RETRY_BASE_DELAY_MS,
} from "../../infrastructure/config";
import {
  createOffice,
  createTaskpaneDocument,
  deferred,
  getTaskpaneMocks,
  getTaskpaneReactMocks,
  makeSuggestion,
  resetTaskpaneHarness,
  teardownTaskpaneHarness,
} from "./TaskpaneTestHelper";
import {
  APPLY_FAILURE_REPORTING_KEY,
  flushTaskpaneWork,
  getRenderedAppProps,
  importTaskpaneRuntime,
  installOfficeRuntime,
} from "./TaskpaneRuntimeTestHelper";

/** The paragraphs a run read; the suggestions of `makeSuggestion` are addressed against them. */
const SNAPSHOT: DocumentSnapshot = {
  paragraphs: [
    { key: "p0", text: "Contexto con texto original.", indented: false, pendingChanges: false },
    { key: "p1", text: "Contexto con y audífonos.", indented: false, pendingChanges: false },
  ],
};

function getRequiredElement(doc: ReturnType<typeof createTaskpaneDocument>, id: string) {
  const el = doc.getElementById(id);
  if (!el) {
    throw new Error(`Missing fake DOM element: ${id}`);
  }
  return el;
}

describe("taskpane entrypoint", () => {
  const taskpaneMocks = getTaskpaneMocks();
  const reactMocks = getTaskpaneReactMocks();
  let warnSpy: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    resetTaskpaneHarness();
    warnSpy = vi.spyOn(console, "warn").mockImplementation(() => {});
  });

  afterEach(() => {
    warnSpy.mockRestore();
    teardownTaskpaneHarness();
  });

  it("boots only for Word and wires top-level handlers plus initial CTA visibility", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.getCleanupPreview.mockResolvedValueOnce({ deletable: 1, kept: 0 });
    taskpaneMocks.getDocumentReviewState.mockResolvedValueOnce({
      pendingStylisticArtifacts: 0,
      hasPendingStylisticArtifacts: false,
      trackChangesActive: true,
    });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();

    expect(reactMocks.createRoot).toHaveBeenCalledWith(getRequiredElement(doc, "container"));

    officeHarness.triggerReady({ host: "Excel" });
    await flushTaskpaneWork();

    expect(reactMocks.render).not.toHaveBeenCalled();

    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);

    expect(reactMocks.render).toHaveBeenCalledOnce();
    expect(taskpaneMocks.orchestratorHandlers).toHaveLength(5);
    expect(taskpaneMocks.retryDecoratorConstructor).toHaveBeenCalledWith(
      expect.any(Object),
      MAX_RETRIES,
      RETRY_BASE_DELAY_MS
    );
    expect(appProps.onAnalyze).toEqual(expect.any(Function));
    expect(appProps.onRetryAnalysis).toEqual(expect.any(Function));
    expect(appProps.onCancelAnalysis).toEqual(expect.any(Function));
    expect(appProps.onRetryAnalysisQuery).toEqual(expect.any(Function));
    expect(appProps.onCleanup).toEqual(expect.any(Function));
    expect(appProps.onDisableTrackChanges).toEqual(expect.any(Function));
    expect(getTaskpaneShellState().cleanupVisible).toBe(true);
    expect(getTaskpaneShellState().disableTrackChangesCtaVisible).toBe(true);
  });

  it("runs the pipeline and publishes progress/results/state through the stores", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.emitter.emitPhaseStart("reading", "Leyendo documento...");
      ctx.emitter.emitProgress(1, 4, "Analizando fragmentos...");
      ctx.emitter.emitComplete(
        [makeSuggestion()],
        {
          successCount: 1,
          failedSuggestions: [],
          pendingAfter: {
            pendingStylisticArtifacts: 1,
            hasPendingStylisticArtifacts: true,
            trackChangesActive: true,
          },
          documentState: "pending-review",
          trackChangesActivatedForBatch: false,
          pendingComments: [],
        },
        [],
        true
      );
    });
    taskpaneMocks.getCleanupPreview.mockResolvedValueOnce({ deletable: 0, kept: 0 });
    taskpaneMocks.getCleanupPreview.mockResolvedValueOnce({ deletable: 1, kept: 0 });

    const { getResultsPanelState, getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);

    await appProps.onAnalyze();
    await flushTaskpaneWork();
    vi.advanceTimersByTime(1000);
    await flushTaskpaneWork();

    expect(taskpaneMocks.run).toHaveBeenCalledOnce();
    expect(taskpaneMocks.run.mock.calls[0][0]).toMatchObject({
      genero: "narrativa-literaria",
      maxChunkSize: DEFAULT_MAX_CHUNK_SIZE,
      documentPort: expect.any(Object),
      analysisPort: expect.any(Object),
      emitter: expect.any(Object),
    });
    expect(getTaskpaneShellState().progress.visible).toBe(false);
    expect(getResultsPanelState().visible).toBe(true);
    expect(getResultsPanelState().cards).toHaveLength(1);
    expect(getTaskpaneShellState().status.message).toBe(
      "1 sugerencia(s) insertada(s) como Track Changes (selección)."
    );
    expect(getTaskpaneShellState().cleanupVisible).toBe(true);
  });

  it("refuses to analyze when the task pane was not served by the hub", async () => {
    const doc = createTaskpaneDocument();
    doc.hubToken = null;
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    await getRenderedAppProps(reactMocks).onAnalyze();

    expect(taskpaneMocks.run).not.toHaveBeenCalled();
    expect(getTaskpaneShellState().status).toMatchObject({
      message:
        "Este panel no recibió el token de Stylistic Hub. Ábrelo desde el hub para analizar.",
      type: "error",
    });
  });

  it("ignores analyze clicks while a run is already in progress", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    const runDeferred = deferred<void>();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(() => runDeferred.promise);

    await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);

    const firstRun = appProps.onAnalyze();
    await Promise.resolve();
    await appProps.onAnalyze();

    expect(taskpaneMocks.run).toHaveBeenCalledOnce();
    expect(warnSpy).toHaveBeenCalledWith(
      "⚠️ [Taskpane] Pipeline ya en ejecución — ignorando click"
    );

    runDeferred.resolve();
    await firstRun;
  });

  it("cancels the active analysis when the progress session exposes active polling", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const runDeferred = deferred<void>();
    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.activeAnalysisId = "a1";
      ctx.emitter.emitProgress(0, 1, "Analizando 1 fragmento(s)...");
      await runDeferred.promise;
    });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    const analyzePromise = appProps.onAnalyze();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().progress.asyncSession.activeAnalysisId).toBe("a1");

    await appProps.onCancelAnalysis();
    runDeferred.resolve();
    await analyzePromise;

    expect(taskpaneMocks.cancelAnalysis).toHaveBeenCalledWith("a1");
    expect(getTaskpaneShellState().status.message).toBe("Análisis cancelado en backend.");
  });

  it("publishes the active analysis to the progress session before the pipeline finishes", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const progressDeferred = deferred<void>();
    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.activeAnalysisId = "a1";
      ctx.emitter.emitProgress(0, 1, "Analizando 1 fragmento(s)...");
      await progressDeferred.promise;
    });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    const analyzePromise = appProps.onAnalyze();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().progress.asyncSession.phase).toBe("polling");
    expect(getTaskpaneShellState().progress.asyncSession.activeAnalysisId).toBe("a1");

    progressDeferred.resolve();
    await analyzePromise;
  });

  it("queries the same analysis again without starting a new one", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
      ctx.snapshot = SNAPSHOT;
      ctx.emitter.emitProgress(0, 1, "Analizando 1 fragmento(s)...");
      ctx.emitter.emitAbort(
        "La consulta del análisis falló localmente: Failed to fetch. Reintentá la consulta."
      );
    });
    taskpaneMocks.getAnalysis.mockResolvedValueOnce({
      analysisId: "a1",
      status: "completed",
      chunks: [{ chunkIndex: 0, status: "completed", suggestions: [makeSuggestion()], dropped: 0 }],
    });

    const { getTaskpaneShellState, getResultsPanelState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().progress.asyncSession.retryableAnalysisId).toBe("a1");

    await appProps.onRetryAnalysisQuery();
    await flushTaskpaneWork();

    expect(taskpaneMocks.getAnalysis).toHaveBeenCalledWith("a1");
    expect(taskpaneMocks.run).toHaveBeenCalledOnce();
    expect(getResultsPanelState().visible).toBe(true);
  });

  describe("retry-query addressing", () => {
    const analysisOf = (...suggestions: ReturnType<typeof makeSuggestion>[]) => ({
      analysisId: "a1",
      status: "completed" as const,
      chunks: [{ chunkIndex: 0, status: "completed" as const, suggestions, dropped: 0 }],
    });

    async function openAnalyzedTaskpane(
      ...snapshotsOfRuns: Array<DocumentSnapshot | undefined>
    ): Promise<ReturnType<typeof getRenderedAppProps>> {
      const doc = createTaskpaneDocument();
      const officeHarness = createOffice();
      installOfficeRuntime({
        getItem: vi.fn(async () => null),
        setItem: vi.fn().mockResolvedValue(undefined),
        removeItem: vi.fn().mockResolvedValue(undefined),
      });
      (globalThis as any).document = doc;
      (globalThis as any).Office = officeHarness.office;
      for (const snapshot of snapshotsOfRuns) {
        taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
          ctx.retryableAnalysisId = "a1";
          ctx.snapshot = snapshot;
          ctx.emitter.emitAbort("La consulta del análisis falló localmente: Failed to fetch.");
        });
      }

      await importTaskpaneRuntime();
      officeHarness.triggerReady({ host: "Word" });
      await flushTaskpaneWork();

      const appProps = getRenderedAppProps(reactMocks);
      const analyzeOnce = async (): Promise<void> => {
        await appProps.onAnalyze();
        await flushTaskpaneWork();
      };
      await analyzeOnce();
      if (snapshotsOfRuns.length > 1) {
        await analyzeOnce();
      }
      return appProps;
    }

    it("addresses a retried suggestion against the snapshot of the run that produced it", async () => {
      const retried = makeSuggestion({ id: "r1", anchor: "y audífonos" });
      taskpaneMocks.getAnalysis.mockResolvedValueOnce(analysisOf(retried));
      const appProps = await openAnalyzedTaskpane(SNAPSHOT);

      await appProps.onRetryAnalysisQuery();
      await flushTaskpaneWork();

      expect(taskpaneMocks.applySuggestions).toHaveBeenCalledExactlyOnceWith(
        [
          {
            suggestion: retried,
            address: { paragraphKey: "p1", offset: 13, length: 11 },
            targetText: "y audífonos",
          },
        ],
        SNAPSHOT,
        undefined
      );
    });

    it("uses the snapshot of the latest run when several runs ended retryable", async () => {
      const retried = makeSuggestion({ id: "r1" });
      const latest: DocumentSnapshot = {
        paragraphs: [
          {
            key: "q0",
            text: "Contexto con texto original.",
            indented: false,
            pendingChanges: false,
          },
        ],
      };
      taskpaneMocks.getAnalysis.mockResolvedValueOnce(analysisOf(retried));
      const appProps = await openAnalyzedTaskpane(SNAPSHOT, latest);

      await appProps.onRetryAnalysisQuery();
      await flushTaskpaneWork();

      expect(taskpaneMocks.applySuggestions).toHaveBeenCalledExactlyOnceWith(
        [
          expect.objectContaining({
            address: { paragraphKey: "q0", offset: 13, length: 14 },
          }),
        ],
        latest,
        undefined
      );
    });

    it("keeps from the document a retried suggestion its snapshot cannot place, and reports it", async () => {
      const unplaceable = makeSuggestion({
        id: "0123456789abcdef",
        context: "no está",
        anchor: "no",
      });
      taskpaneMocks.getAnalysis.mockResolvedValueOnce(analysisOf(unplaceable));
      const appProps = await openAnalyzedTaskpane(SNAPSHOT);

      await appProps.onRetryAnalysisQuery();
      await flushTaskpaneWork();

      expect(taskpaneMocks.applySuggestions).toHaveBeenCalledExactlyOnceWith(
        [],
        SNAPSHOT,
        undefined
      );
      expect(taskpaneMocks.reportApplyFailure).toHaveBeenCalledExactlyOnceWith(
        expect.objectContaining({
          suggestionId: "0123456789abcdef",
          reason: "not-found",
          stage: "context",
        })
      );
    });

    it("fails when the run that ended retryable left no snapshot", async () => {
      taskpaneMocks.getAnalysis.mockResolvedValueOnce(analysisOf(makeSuggestion()));
      const appProps = await openAnalyzedTaskpane(undefined);

      await expect(appProps.onRetryAnalysisQuery()).rejects.toThrow(
        "A retried analysis has no paragraph snapshot to address its suggestions."
      );

      expect(taskpaneMocks.applySuggestions).not.toHaveBeenCalled();
    });
  });

  it("publishes a retry-query error surface instead of returning to the idle hero", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
      ctx.snapshot = SNAPSHOT;
      ctx.emitter.emitProgress(0, 1, "Analizando 1 fragmento(s)...");
      ctx.emitter.emitAbort(
        "La consulta del análisis falló localmente: Failed to fetch. Reintentá la consulta."
      );
    });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().analysisError).toEqual({
      message: "La consulta del análisis falló localmente: Failed to fetch. Reintentá la consulta.",
      retryKind: "retry-query",
      visible: true,
    });
    expect(getTaskpaneShellState().progress.visible).toBe(false);
  });

  it("publishes a full-retry error surface for terminal backend failures", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.chunkErrors = ["The model request failed: 400 MissingSessionID"];
      ctx.emitter.emitProgress(1, 1, "Fragmentos terminados: 1 de 1.");
      ctx.emitter.emitAbort("El análisis falló: The model request failed: 400 MissingSessionID");
    });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().analysisError).toEqual({
      message: "El análisis falló: The model request failed: 400 MissingSessionID",
      retryKind: "full-retry",
      visible: true,
    });
    expect(getTaskpaneShellState().progress.visible).toBe(false);
  });

  it("clears the persisted analysis error once a retry-query succeeds", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
      ctx.snapshot = SNAPSHOT;
      ctx.emitter.emitProgress(0, 1, "Analizando 1 fragmento(s)...");
      ctx.emitter.emitAbort(
        "La consulta del análisis falló localmente: Failed to fetch. Reintentá la consulta."
      );
    });
    taskpaneMocks.getAnalysis.mockResolvedValueOnce({
      analysisId: "a1",
      status: "completed",
      chunks: [{ chunkIndex: 0, status: "completed", suggestions: [makeSuggestion()], dropped: 0 }],
    });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();
    await appProps.onRetryAnalysisQuery();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().analysisError.visible).toBe(false);
  });

  /** Runs a retry-query whose apply leaves one not-found suggestion. */
  async function runRetryQueryWithOneNotFound(
    storedReporting: string | null,
    pendingComments: unknown[] = []
  ): Promise<void> {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    installOfficeRuntime({
      getItem: vi.fn(async (key: string) =>
        key === APPLY_FAILURE_REPORTING_KEY ? storedReporting : null
      ),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;
    const stale = makeSuggestion({ id: "0123456789abcdef", anchor: "y audífonos" });

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
      ctx.snapshot = SNAPSHOT;
      ctx.emitter.emitAbort("La consulta del análisis falló localmente: Failed to fetch.");
    });
    taskpaneMocks.getAnalysis.mockResolvedValueOnce({
      analysisId: "a1",
      status: "completed",
      chunks: [{ chunkIndex: 0, status: "completed", suggestions: [stale], dropped: 0 }],
    });
    taskpaneMocks.applySuggestions.mockResolvedValueOnce({
      successCount: 0,
      failedSuggestions: [
        {
          suggestion: stale,
          reason: "not-found",
          message: "Anchor no encontrado en el contexto",
          locateFailure: { stage: "anchor" },
        },
      ],
      pendingAfter: {
        pendingStylisticArtifacts: 0,
        hasPendingStylisticArtifacts: false,
        trackChangesActive: true,
      },
      documentState: "idle",
      trackChangesActivatedForBatch: false,
      pendingComments,
    });

    await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();
    await appProps.onRetryAnalysisQuery();
    await flushTaskpaneWork();
  }

  it("reports not-found suggestions applied by a retry-query to the hub", async () => {
    await runRetryQueryWithOneNotFound(null);

    expect(taskpaneMocks.reportApplyFailure).toHaveBeenCalledWith({
      suggestionId: "0123456789abcdef",
      documentId: "8f14e45f-ceea-467a-a866-051b5c2b1b1a",
      reason: "not-found",
      stage: "anchor",
      message: "Anchor no encontrado en el contexto",
    });
  });

  it("inserts the comments of suggestions applied by a retry-query after showing them", async () => {
    const comments = [{ suggestionId: "s-9", tag: "stylistic-s-9", content: "[Léxico]\nporque" }];

    await runRetryQueryWithOneNotFound(null, comments);

    expect(taskpaneMocks.insertPendingComments).toHaveBeenCalledWith(comments);
  });

  it("reports nothing to the hub when the user turned apply-failure reporting off", async () => {
    await runRetryQueryWithOneNotFound("off");

    expect(taskpaneMocks.reportApplyFailure).not.toHaveBeenCalled();
  });

  it("keeps the retry-query affordance with the real cause when the query fails again", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
      ctx.snapshot = SNAPSHOT;
      ctx.emitter.emitAbort(
        "La consulta del análisis falló localmente: Failed to fetch. Reintentá la consulta."
      );
    });
    taskpaneMocks.getAnalysis.mockRejectedValueOnce(new Error("Failed to fetch"));

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();
    await appProps.onRetryAnalysisQuery();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().analysisError).toEqual({
      message:
        "La consulta volvió a fallar localmente: Failed to fetch. Puedes reintentar otra vez.",
      retryKind: "retry-query",
      visible: true,
    });
    expect(getTaskpaneShellState().progress.asyncSession.retryableAnalysisId).toBe("a1");
  });

  it("offers a full retry with the hub's reason when the hub is not ready", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.backendUnavailable = true;
      ctx.emitter.emitAbort("Choose a provider and a model in the hub.");
    });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().analysisError).toEqual({
      message: "Choose a provider and a model in the hub.",
      retryKind: "full-retry",
      visible: true,
    });
  });

  it("delegates cleanup and hides the cleanup CTA when no comments remain", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.cleanupResolvedComments.mockResolvedValueOnce({ deleted: 2, kept: 0 });

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);

    await appProps.onCleanup();

    expect(taskpaneMocks.cleanupResolvedComments).toHaveBeenCalledOnce();
    expect(getTaskpaneShellState().cleanupVisible).toBe(false);
    expect(getTaskpaneShellState().status.message).toBe(
      "2 comentario(s) eliminado(s), 0 conservado(s)."
    );
  });

  it("delegates disabling Track Changes and hides the CTA afterward", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);

    await appProps.onDisableTrackChanges();

    expect(taskpaneMocks.disableTrackChanges).toHaveBeenCalledOnce();
    expect(getTaskpaneShellState().disableTrackChangesCtaVisible).toBe(false);
    expect(getTaskpaneShellState().status.message).toBe("Control de cambios desactivado.");
  });
});
