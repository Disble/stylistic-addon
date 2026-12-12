import { beforeEach, describe, expect, it, vi } from "vitest";

/** Mutable store states the mocked store hooks read from. */
const stores = vi.hoisted(() => ({
  selection: { hasSelection: false, charCount: 0, preview: "" },
  shell: { isAnalyzeLoading: false, progress: { visible: false } },
}));

vi.mock("../../../SelectionPreviewStore", () => ({
  useSelectionPreviewStore: () => stores.selection,
}));

vi.mock("../../../TaskpaneShellStore", () => ({
  useTaskpaneShellStore: (selector: (state: typeof stores.shell) => unknown) =>
    selector(stores.shell),
}));

vi.mock("../SelectionPreview.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useSelectionPreviewStyles: () => styleSlots() };
});

import { useSelectionPreview } from "../SelectionPreview.hooks";

describe("useSelectionPreview", () => {
  beforeEach(() => {
    stores.selection = { hasSelection: false, charCount: 0, preview: "" };
    stores.shell = { isAnalyzeLoading: false, progress: { visible: false } };
  });

  it("stays hidden without a selection", () => {
    expect(useSelectionPreview().isVisible).toBe(false);
  });

  it("shows the selection size, preview and classes when a selection exists and nothing runs", () => {
    stores.selection = { hasSelection: true, charCount: 5, preview: "Hola." };

    const view = useSelectionPreview();

    expect(view).toMatchObject({ isVisible: true, charCount: 5, preview: "Hola." });
    expect(view.classes.root).toBe("root");
    expect(view.classes.label).toBe("label");
  });

  it("hides while the analysis is loading", () => {
    stores.selection = { hasSelection: true, charCount: 5, preview: "Hola." };
    stores.shell = { isAnalyzeLoading: true, progress: { visible: false } };

    expect(useSelectionPreview().isVisible).toBe(false);
  });

  it("hides while the progress is visible", () => {
    stores.selection = { hasSelection: true, charCount: 5, preview: "Hola." };
    stores.shell = { isAnalyzeLoading: false, progress: { visible: true } };

    expect(useSelectionPreview().isVisible).toBe(false);
  });
});
