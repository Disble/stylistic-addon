import { describe, expect, it, vi } from "vitest";

vi.mock("../SettingsSaveBar.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useSettingsSaveBarStyles: () => styleSlots() };
});

import { SettingsSaveBar } from "../SettingsSaveBar";
import { useSettingsSaveBar } from "../SettingsSaveBar.hooks";

describe("useSettingsSaveBar", () => {
  it("exposes the four style slots of the bar", () => {
    expect(useSettingsSaveBar()).toEqual({
      root: "root",
      error: "error",
      actions: "actions",
      saveButton: "saveButton",
    });
  });

  it("feeds those classes to the rendered bar", () => {
    const view = SettingsSaveBar({ isDirty: true, isSaving: false, onSave: vi.fn() });

    expect(view.props.className).toBe("root");
  });
});
