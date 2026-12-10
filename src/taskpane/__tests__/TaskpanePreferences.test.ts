import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  createOffice,
  createTaskpaneDocument,
  getTaskpaneReactMocks,
  resetTaskpaneHarness,
  teardownTaskpaneHarness,
} from "./TaskpaneTestHelper";
import {
  APPLY_FAILURE_REPORTING_KEY,
  WORD_COMMENTS_KEY,
  flushTaskpaneWork,
  getRenderedAppProps,
  importTaskpaneRuntime,
  installOfficeRuntime,
} from "./TaskpaneRuntimeTestHelper";

describe("taskpane preferences", () => {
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

  it("hydrates the apply-failure reporting choice, on unless the user turned it off", async () => {
    const officeHarness = createOffice();
    installOfficeRuntime({
      getItem: vi.fn(async (key: string) => (key === APPLY_FAILURE_REPORTING_KEY ? "off" : null)),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = createTaskpaneDocument();
    (globalThis as any).Office = officeHarness.office;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    expect(getTaskpaneShellState().reportApplyFailures).toBe(true);
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().reportApplyFailures).toBe(false);
  });

  it("hydrates the Word comments choice, on unless the user turned it off", async () => {
    const officeHarness = createOffice();
    installOfficeRuntime({
      getItem: vi.fn(async (key: string) => (key === WORD_COMMENTS_KEY ? "off" : null)),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = createTaskpaneDocument();
    (globalThis as any).Office = officeHarness.office;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    expect(getTaskpaneShellState().insertWordComments).toBe(true);
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().insertWordComments).toBe(false);
  });

  it("keeps Word comments on when the user never chose", async () => {
    const officeHarness = createOffice();
    installOfficeRuntime({
      getItem: vi.fn().mockResolvedValue(null),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as any).document = createTaskpaneDocument();
    (globalThis as any).Office = officeHarness.office;

    const { getTaskpaneShellState } = await importTaskpaneRuntime();
    officeHarness.triggerReady({ host: "Word" });
    await flushTaskpaneWork();

    expect(getTaskpaneShellState().insertWordComments).toBe(true);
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

  it("exposes savePreferences as an App prop and persists every setting atomically", async () => {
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
    const result = await appProps.savePreferences({
      correctionInstructions: "Vigilá Y.",
      analysisProfile: "general",
      reportApplyFailures: false,
      insertWordComments: false,
    });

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
    expect(storage.setItem).toHaveBeenCalledWith(APPLY_FAILURE_REPORTING_KEY, "off");
    expect(getTaskpaneShellState().reportApplyFailures).toBe(false);
    expect(storage.setItem).toHaveBeenCalledWith(WORD_COMMENTS_KEY, "off");
    expect(getTaskpaneShellState().insertWordComments).toBe(false);
  });

  it("does NOT persist the profile or the switches when the backend save fails", async () => {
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

    await expect(
      appProps.savePreferences({
        correctionInstructions: "Vigilá Y.",
        analysisProfile: "general",
        reportApplyFailures: false,
        insertWordComments: false,
      })
    ).rejects.toMatchObject({
      reason: "unauthenticated",
    });
    expect(storage.setItem).not.toHaveBeenCalled();
    expect(getTaskpaneShellState().selectedGenero).toBe(initialProfile);
    expect(getTaskpaneShellState().reportApplyFailures).toBe(true);
    expect(getTaskpaneShellState().insertWordComments).toBe(true);
  });
});
