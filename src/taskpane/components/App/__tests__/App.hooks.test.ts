import { beforeEach, describe, expect, it, vi } from "vitest";
import { renderHook } from "../../../__tests__/HookRuntimeTestHelper";

/** Mutable store states and spies the mocked stores expose to the hook. */
const stores = vi.hoisted(() => ({
  shell: {
    analysisError: { visible: false },
    isAnalyzeLoading: false,
    isRestoringReview: false,
    progress: { visible: false },
  } as Record<string, unknown>,
  view: { view: "main" },
  results: { visible: false, cards: [] as unknown[] },
  setTaskpaneView: vi.fn(),
}));

vi.mock("../../../TaskpaneShellStore", () => ({
  useTaskpaneShellStore: () => stores.shell,
}));

vi.mock("../../../TaskpaneViewStore", () => ({
  useTaskpaneViewStore: () => stores.view,
  setTaskpaneView: stores.setTaskpaneView,
}));

vi.mock("../../../ResultsPanelStore", () => ({
  useResultsPanelStore: (selector: (state: typeof stores.results) => unknown) =>
    selector(stores.results),
}));

vi.mock("../App.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAppStyles: () => styleSlots() };
});

import { useApp, useAppClasses } from "../App.hooks";

describe("useAppClasses", () => {
  it("exposes the workflow and toolbar classes", () => {
    expect(useAppClasses()).toEqual({ workflow: "workflow", toolbar: "toolbar" });
  });
});

describe("useApp", () => {
  beforeEach(() => {
    stores.shell = {
      analysisError: { visible: false },
      isAnalyzeLoading: false,
      isRestoringReview: false,
      progress: { visible: false },
    };
    stores.view = { view: "main" };
    stores.results = { visible: false, cards: [] };
    stores.setTaskpaneView.mockReset();
  });

  it("is idle, with nothing finished, before any analysis", () => {
    const { result } = renderHook(() => useApp());

    expect(result.current).toMatchObject({
      isIdle: true,
      isRestoringReview: false,
      isReviewFinished: false,
      isHeroError: false,
      isHeroProgress: false,
    });
    expect(result.current.viewState).toBe(stores.view);
    expect(result.current.shellState).toBe(stores.shell);
  });

  it("shows the waiting screen while an analysis runs", () => {
    stores.shell = { ...stores.shell, isAnalyzeLoading: true };

    const { result } = renderHook(() => useApp());

    expect(result.current).toMatchObject({ isHeroProgress: true, isIdle: false });
  });

  it("flags the finished review when every visible card is settled", () => {
    stores.results = {
      visible: true,
      cards: [{ cardGroup: "processed", isResolving: false }],
    };

    const { result } = renderHook(() => useApp());

    expect(result.current.isReviewFinished).toBe(true);
    expect(result.current.isIdle).toBe(false);
  });

  it("opens and closes the settings view through the view store", () => {
    const { result } = renderHook(() => useApp());

    result.current.handleOpenSettings();
    result.current.handleCloseSettings();

    expect(stores.setTaskpaneView.mock.calls).toEqual([["settings"], ["main"]]);
  });
});
