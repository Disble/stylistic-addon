import { beforeEach, describe, expect, it, vi } from "vitest";
import {
  flushPromises,
  renderHook,
  type RenderedHook,
} from "../../../__tests__/HookRuntimeTestHelper";

/** Mutable shell state and spies the mocked shell store exposes to the hook. */
const shell = vi.hoisted(() => ({
  state: {
    selectedGenero: "general",
    reportApplyFailures: true,
    insertWordComments: true,
    isAnalyzeLoading: false,
  } as Record<string, unknown>,
  showTaskpaneStatus: vi.fn(),
}));

vi.mock("../../../TaskpaneShellStore", () => ({
  useTaskpaneShellStore: (selector: (state: Record<string, unknown>) => unknown) =>
    selector(shell.state),
  showTaskpaneStatus: shell.showTaskpaneStatus,
}));

vi.mock("../SettingsView.styles", () => ({
  useSettingsViewStyles: () => ({
    root: "root",
    header: "header",
    backButton: "backButton",
    title: "title",
    body: "body",
  }),
}));

import { UserCorrectionPreferencesError } from "../../../../domain/user-preferences/UserCorrectionPreferencesError";
import {
  SETTINGS_SAVE_GENERIC_ERROR_MESSAGE,
  SETTINGS_SAVE_NETWORK_ERROR_MESSAGE,
  SETTINGS_SAVE_SUCCESS_MESSAGE,
} from "../SettingsView.constants";
import { useSettingsView } from "../SettingsView.hooks";
import type { SettingsViewState } from "../SettingsView.types";

/** Preferences the backend echoes after loading or saving. */
const STORED = { correctionInstructions: "Usa voseo.", correctionInstructionsMaxLength: 500 };

/** Mounts the hook with the given backend doubles and returns the live view state. */
function mount(
  loadPreferences = vi.fn().mockResolvedValue(STORED),
  savePreferences = vi.fn().mockResolvedValue(STORED)
): {
  view: RenderedHook<SettingsViewState>;
  loadPreferences: typeof loadPreferences;
  savePreferences: typeof savePreferences;
} {
  const view = renderHook(() => useSettingsView({ loadPreferences, savePreferences }));
  return { view, loadPreferences, savePreferences };
}

describe("useSettingsView", () => {
  beforeEach(() => {
    shell.state = {
      selectedGenero: "general",
      reportApplyFailures: true,
      insertWordComments: true,
      isAnalyzeLoading: false,
    };
    shell.showTaskpaneStatus.mockReset();
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
    vi.spyOn(console, "error").mockImplementation(() => undefined);
  });

  it("starts loading and hydrates the draft and the max length from the backend", async () => {
    const { view, loadPreferences } = mount();

    expect(view.result.current.isLoadingPreferences).toBe(true);

    await flushPromises();

    expect(loadPreferences).toHaveBeenCalledTimes(1);
    expect(view.result.current.isLoadingPreferences).toBe(false);
    expect(view.result.current.correctionInstructionsDraft).toBe("Usa voseo.");
    expect(view.result.current.correctionInstructionsMaxLength).toBe(500);
    expect(view.result.current.isDirty).toBe(false);
  });

  it("keeps an empty draft when the stored instructions are cleared", async () => {
    const { view } = mount(
      vi
        .fn()
        .mockResolvedValue({ correctionInstructions: null, correctionInstructionsMaxLength: 90 })
    );

    await flushPromises();

    expect(view.result.current.correctionInstructionsDraft).toBe("");
    expect(view.result.current.correctionInstructionsMaxLength).toBe(90);
  });

  it("swallows a load failure, logs it and keeps the form usable", async () => {
    const { view } = mount(vi.fn().mockRejectedValue(new Error("offline")));
    const initialMaxLength = view.result.current.correctionInstructionsMaxLength;

    await flushPromises();

    expect(console.warn).toHaveBeenCalledTimes(1);
    expect(view.result.current.isLoadingPreferences).toBe(false);
    expect(view.result.current.correctionInstructionsDraft).toBe("");
    expect(view.result.current.correctionInstructionsMaxLength).toBe(initialMaxLength);
    expect(view.result.current.saveError).toBeUndefined();
  });

  it("does not apply a load that finishes after the view was left", async () => {
    let resolveLoad: (value: typeof STORED) => void = () => undefined;
    const { view } = mount(
      vi.fn().mockReturnValue(new Promise<typeof STORED>((resolve) => (resolveLoad = resolve)))
    );

    view.unmount();
    resolveLoad(STORED);
    await flushPromises();

    expect(view.result.current.isLoadingPreferences).toBe(true);
    expect(view.result.current.correctionInstructionsDraft).toBe("");
  });

  it("mirrors the shell: persisted values as drafts and the form locked while analyzing", async () => {
    shell.state = { ...shell.state, selectedGenero: "ensayo-academico", isAnalyzeLoading: true };
    const { view } = mount();
    await flushPromises();

    expect(view.result.current.profileDraft).toBe("ensayo-academico");
    expect(view.result.current.reportApplyFailuresDraft).toBe(true);
    expect(view.result.current.insertWordCommentsDraft).toBe(true);
    expect(view.result.current.isFormDisabled).toBe(true);
    expect(view.result.current.classes.root).toBe("root");
    expect(view.result.current.analysisProfileOptions.length).toBeGreaterThan(0);
  });

  it("marks the form dirty as soon as any field moves away from the saved value", async () => {
    const { view } = mount();
    await flushPromises();

    view.result.current.onProfileChange("periodismo-cultural");
    expect(view.result.current.profileDraft).toBe("periodismo-cultural");
    expect(view.result.current.isDirty).toBe(true);

    view.result.current.onProfileChange("general");
    expect(view.result.current.isDirty).toBe(false);

    view.result.current.onReportApplyFailuresChange(false);
    expect(view.result.current.reportApplyFailuresDraft).toBe(false);
    expect(view.result.current.isDirty).toBe(true);

    view.result.current.onReportApplyFailuresChange(true);
    view.result.current.onInsertWordCommentsChange(false);
    expect(view.result.current.insertWordCommentsDraft).toBe(false);
    expect(view.result.current.isDirty).toBe(true);

    view.result.current.onInsertWordCommentsChange(true);
    view.result.current.onCorrectionInstructionsChange("Otra cosa");
    expect(view.result.current.correctionInstructionsDraft).toBe("Otra cosa");
    expect(view.result.current.isDirty).toBe(true);
  });

  it("saves the normalized draft, resets the overrides and announces the success", async () => {
    const { view, savePreferences } = mount(
      undefined,
      vi.fn().mockResolvedValue({
        correctionInstructions: "Nuevo",
        correctionInstructionsMaxLength: 700,
      })
    );
    await flushPromises();

    view.result.current.onProfileChange("ensayo-academico");
    view.result.current.onCorrectionInstructionsChange("  Nuevo  ");
    view.result.current.onSave();
    expect(view.result.current.isSaving).toBe(true);
    await flushPromises();

    expect(savePreferences).toHaveBeenCalledWith({
      correctionInstructions: "Nuevo",
      analysisProfile: "ensayo-academico",
      reportApplyFailures: true,
      insertWordComments: true,
    });
    expect(shell.showTaskpaneStatus).toHaveBeenCalledWith(SETTINGS_SAVE_SUCCESS_MESSAGE, "success");
    expect(view.result.current.isSaving).toBe(false);
    expect(view.result.current.correctionInstructionsDraft).toBe("Nuevo");
    expect(view.result.current.correctionInstructionsMaxLength).toBe(700);
    expect(view.result.current.profileDraft).toBe("general");
  });

  it("sends null instructions when the draft is blank", async () => {
    const { view, savePreferences } = mount();
    await flushPromises();

    view.result.current.onCorrectionInstructionsChange("   ");
    view.result.current.onSave();
    await flushPromises();

    expect(savePreferences).toHaveBeenCalledWith(
      expect.objectContaining({ correctionInstructions: null })
    );
  });

  it("shows a typed error inline and in the status bar when the save fails", async () => {
    const { view } = mount(
      undefined,
      vi.fn().mockRejectedValue(new UserCorrectionPreferencesError("network", "sin red"))
    );
    await flushPromises();

    view.result.current.onCorrectionInstructionsChange("Cambio");
    view.result.current.onSave();
    await flushPromises();

    expect(view.result.current.saveError).toBe(SETTINGS_SAVE_NETWORK_ERROR_MESSAGE);
    expect(shell.showTaskpaneStatus).toHaveBeenCalledWith(
      SETTINGS_SAVE_NETWORK_ERROR_MESSAGE,
      "error"
    );
    expect(view.result.current.isSaving).toBe(false);
    expect(view.result.current.correctionInstructionsDraft).toBe("Cambio");

    view.result.current.onCorrectionInstructionsChange("Cambio 2");
    expect(view.result.current.saveError).toBeUndefined();
  });

  it("falls back to the generic message for an unexpected failure", async () => {
    const { view } = mount(undefined, vi.fn().mockRejectedValue(new Error("boom")));
    await flushPromises();

    view.result.current.onSave();
    await flushPromises();

    expect(view.result.current.saveError).toBe(SETTINGS_SAVE_GENERIC_ERROR_MESSAGE);
  });

  it("ignores a second save while one is in flight", async () => {
    let resolveSave: (value: typeof STORED) => void = () => undefined;
    const { view, savePreferences } = mount(
      undefined,
      vi.fn().mockReturnValue(new Promise<typeof STORED>((resolve) => (resolveSave = resolve)))
    );
    await flushPromises();

    view.result.current.onSave();
    view.result.current.onSave();
    expect(savePreferences).toHaveBeenCalledTimes(1);

    resolveSave(STORED);
    await flushPromises();
    expect(view.result.current.isSaving).toBe(false);
  });
});
