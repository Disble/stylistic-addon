import { describe, expect, it } from "vitest";
import { findElements } from "../../../__tests__/ElementTreeTestHelper";
import { SelectionPreview } from "../SelectionPreview";
import type { SelectionPreviewProps } from "../SelectionPreview.types";

/** Builds the preview props for a visible selection of 12 characters. */
function makeProps(overrides: Partial<SelectionPreviewProps> = {}): SelectionPreviewProps {
  return {
    isVisible: true,
    charCount: 12,
    preview: "Hola mundo!!",
    classes: { root: "root", icon: "icon", label: "label" },
    ...overrides,
  };
}

describe("SelectionPreview", () => {
  it("renders nothing when there is no visible selection", () => {
    expect(SelectionPreview(makeProps({ isVisible: false }))).toBeNull();
  });

  it("announces the selection size and quotes its preview in the tooltip", () => {
    const view = SelectionPreview(makeProps());
    const [strip] = findElements(view, (element) => element.props.id === "selection-preview");
    const [label] = findElements(view, (element) => element.props.className === "label");

    expect(view?.props.content).toBe("“Hola mundo!!”");
    expect(strip.props.role).toBe("status");
    expect(strip.props.className).toBe("root");
    expect(label.props.children).toEqual(["Selección activa · ", 12, " caracteres"]);
  });
});
