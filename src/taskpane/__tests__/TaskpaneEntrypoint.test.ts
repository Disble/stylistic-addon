import type * as React from "react";
import { isValidElement } from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { AppProps } from "../components/App";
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
  importTaskpane,
  makeSuggestion,
  resetTaskpaneHarness,
  teardownTaskpaneHarness,
} from "./TaskpaneTestHelper";

function getRequiredElement(doc: ReturnType<typeof createTaskpaneDocument>, id: string) {
  const el = doc.getElementById(id);
  if (!el) {
    throw new Error(`Missing fake DOM element: ${id}`);
  }
  return el;
}

function getRenderedAppProps(reactMocks: ReturnType<typeof getTaskpaneReactMocks>): AppProps {
  const lastRenderCall = reactMocks.render.mock.calls[reactMocks.render.mock.calls.length - 1];
  const renderedTree = lastRenderCall?.[0];

  if (!isValidElement<{ children?: React.ReactNode }>(renderedTree)) {
    throw new Error("Missing rendered App element in React mock tree");
  }

  const appElement = renderedTree.props.children;
  if (!isValidElement<AppProps>(appElement)) {
    throw new Error("Missing rendered App element in React mock tree");
  }

  return appElement.props;
}

async function importTaskpaneRuntime() {
  await importTaskpane();

  const [resultsPanelStore, taskpaneShellStore] = await Promise.all([
    import("../ResultsPanelStore"),
    import("../TaskpaneShellStore"),
  ]);

  return {
    getResultsPanelState: resultsPanelStore.getResultsPanelState,
    resetResultsPanelState: resultsPanelStore.resetResultsPanelState,
    getTaskpaneShellState: taskpaneShellStore.getTaskpaneShellState,
    resetTaskpaneShellState: taskpaneShellStore.resetTaskpaneShellState,
    setTaskpaneSelectedGenero: taskpaneShellStore.setTaskpaneSelectedGenero,
  };
}

type OfficeRuntimeStorageMock = {
  getItem: ReturnType<typeof vi.fn>;
  setItem: ReturnType<typeof vi.fn>;
  removeItem: ReturnType<typeof vi.fn>;
};

function installOfficeRuntime(storage?: OfficeRuntimeStorageMock): OfficeRuntimeStorageMock {
  const resolvedStorage =
    storage ??
    ({
      getItem: vi.fn().mockResolvedValue(null),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    } satisfies OfficeRuntimeStorageMock);

  (
    globalThis as unknown as { OfficeRuntime?: { storage?: OfficeRuntimeStorageMock } }
  ).OfficeRuntime = { storage: resolvedStorage };

  return resolvedStorage;
}

async function flushTaskpaneWork(times = 8) {
  await Array.from({ length: times }).reduce<Promise<void>>(
    (pending) => pending.then(() => undefined),
    Promise.resolve()
  );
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
    expect(taskpaneMocks.orchestratorHandlers).toHaveLength(7);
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

  it("publishes a retry-query error surface instead of returning to the idle hero", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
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

  it("reports not-found suggestions applied by a retry-query to the hub", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;
    const stale = makeSuggestion({ id: "0123456789abcdef", anchor: "y audífonos" });

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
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
          locateFailure: { stage: "anchor", observedText: "El reloj y los audífonos." },
        },
      ],
      pendingAfter: {
        pendingStylisticArtifacts: 0,
        hasPendingStylisticArtifacts: false,
        trackChangesActive: true,
      },
      documentState: "idle",
      trackChangesActivatedForBatch: false,
    });

    await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    await appProps.onAnalyze();
    await flushTaskpaneWork();
    await appProps.onRetryAnalysisQuery();
    await flushTaskpaneWork();

    expect(taskpaneMocks.reportApplyFailure).toHaveBeenCalledWith({
      suggestionId: "0123456789abcdef",
      documentId: "8f14e45f-ceea-467a-a866-051b5c2b1b1a",
      reason: "not-found",
      stage: "anchor",
      message: "Anchor no encontrado en el contexto",
      observedText: "El reloj y los audífonos.",
    });
  });

  it("keeps the retry-query affordance with the real cause when the query fails again", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    taskpaneMocks.run.mockImplementationOnce(async (ctx) => {
      ctx.retryableAnalysisId = "a1";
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

  it("hydrates the persisted analysis profile only when the stored id is known", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    const storage = installOfficeRuntime({
      getItem: vi.fn().mockResolvedValue("ensayo-academico"),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    expect(storage.getItem).toHaveBeenCalledWith("stylistic.preferences.analysis-profile.v1");
    expect(getTaskpaneShellState().selectedGenero).toBe("ensayo-academico");
  });

  it("ignores invalid persisted analysis profile ids and keeps the default", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    installOfficeRuntime({
      getItem: vi.fn().mockResolvedValue("perfil-inexistente"),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().selectedGenero).toBe("narrativa-literaria");
  });

  it("does NOT auto-persist analysis profile changes after bootstrap", async () => {
    // Settings is now draft + Save: changing the shell store directly must
    // not write to OfficeRuntime. Persistence only happens via the save flow.
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    const storage = installOfficeRuntime({
      getItem: vi.fn().mockResolvedValue(null),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const { setTaskpaneSelectedGenero: setSelectedGeneroFromStore } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();
    storage.setItem.mockClear();

    setSelectedGeneroFromStore("general");
    await flushTaskpaneWork();

    expect(storage.setItem).not.toHaveBeenCalled();
  });

  it("exposes loadPreferences as an App prop wired to the hub preferences endpoint", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    installOfficeRuntime();
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;
    const fetchMock = vi.fn().mockResolvedValue(
      new Response(
        JSON.stringify({
          correctionInstructions: "Vigilá X.",
          correctionInstructionsMaxLength: 4000,
        }),
        { status: 200, headers: { "content-type": "application/json" } }
      )
    );
    (globalThis as any).fetch = fetchMock;

    await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    const appProps = getRenderedAppProps(reactMocks);
    const result = await appProps.loadPreferences();

    expect(result).toEqual({
      correctionInstructions: "Vigilá X.",
      correctionInstructionsMaxLength: 4000,
    });
    expect(fetchMock).toHaveBeenCalledWith(
      expect.stringMatching(/\/api\/v1\/preferences$/),
      expect.objectContaining({ method: "GET" })
    );
  });

  it("exposes savePreferences as an App prop and persists profile + instructions atomically", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    const storage = installOfficeRuntime({
      getItem: vi.fn().mockResolvedValue(null),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;

    const putResponseBody = {
      correctionInstructions: "Vigilá Y.",
      correctionInstructionsMaxLength: 4000,
    };
    const fetchMock = vi.fn().mockImplementation(
      async () =>
        new Response(JSON.stringify(putResponseBody), {
          status: 200,
          headers: { "content-type": "application/json" },
        })
    );
    (globalThis as any).fetch = fetchMock;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();
    storage.setItem.mockClear();

    const appProps = getRenderedAppProps(reactMocks);
    const result = await appProps.savePreferences("Vigilá Y.", "general");

    expect(result).toEqual(putResponseBody);
    expect(fetchMock).toHaveBeenCalledWith(
      expect.stringMatching(/\/api\/v1\/preferences$/),
      expect.objectContaining({
        method: "PUT",
        body: JSON.stringify({ correctionInstructions: "Vigilá Y." }),
      })
    );
    expect(storage.setItem).toHaveBeenCalledWith(
      "stylistic.preferences.analysis-profile.v1",
      "general"
    );
    expect(getTaskpaneShellState().selectedGenero).toBe("general");
  });

  it("does NOT persist the profile when the backend save fails", async () => {
    const doc = createTaskpaneDocument();
    const officeHarness = createOffice();
    const storage = installOfficeRuntime({
      getItem: vi.fn().mockResolvedValue(null),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = doc;
    (globalThis as any).Office = officeHarness.office;
    const fetchMock = vi.fn().mockResolvedValue(
      new Response(JSON.stringify({ error: "unauthenticated" }), {
        status: 401,
        headers: { "content-type": "application/json" },
      })
    );
    (globalThis as any).fetch = fetchMock;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();
    storage.setItem.mockClear();
    const initialProfile = getTaskpaneShellState().selectedGenero;

    const appProps = getRenderedAppProps(reactMocks);

    await expect(appProps.savePreferences("Vigilá Y.", "general")).rejects.toMatchObject({
      reason: "unauthenticated",
    });
    expect(storage.setItem).not.toHaveBeenCalled();
    expect(getTaskpaneShellState().selectedGenero).toBe(initialProfile);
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
