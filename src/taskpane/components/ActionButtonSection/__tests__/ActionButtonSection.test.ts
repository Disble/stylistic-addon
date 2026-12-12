import * as React from "react";
import { describe, expect, it, vi } from "vitest";
import { getByTestId, findElements } from "../../../__tests__/ElementTreeTestHelper";
import { ActionButtonSection } from "../ActionButtonSection";
import type { ActionButtonSectionProps } from "../ActionButtonSection.types";

/** Builds the section props, letting a test override any of them. */
function makeProps(overrides: Partial<ActionButtonSectionProps> = {}): ActionButtonSectionProps {
  return {
    appearance: "primary",
    label: "Limpiar",
    loadingLabel: "Limpiando...",
    icon: React.createElement("i", { "data-testid": "idle-icon" }),
    buttonTestId: "action-button",
    spinnerTestId: "action-spinner",
    classes: { root: "root-class", button: "button-class" },
    isLoading: false,
    onAction: vi.fn(),
    ...overrides,
  };
}

describe("ActionButtonSection", () => {
  it("renders nothing when it is hidden", () => {
    expect(ActionButtonSection(makeProps({ isVisible: false }))).toBeNull();
  });

  it("is visible by default and shows the idle label, icon and classes", () => {
    const view = ActionButtonSection(makeProps());
    const button = getByTestId(view, "action-button");

    expect(view?.props.className).toBe("root-class");
    expect(button.props.className).toBe("button-class");
    expect(button.props.appearance).toBe("primary");
    expect(button.props["aria-label"]).toBe("Limpiar");
    expect(button.props.children).toBe("Limpiar");
    expect(button.props.disabled).toBe(false);
    expect(button.props.icon.props["data-testid"]).toBe("idle-icon");
  });

  it("swaps the icon for a spinner and the label while loading, and disables the button", () => {
    const view = ActionButtonSection(makeProps({ isLoading: true }));
    const button = getByTestId(view, "action-button");

    expect(button.props.children).toBe("Limpiando...");
    expect(button.props.disabled).toBe(true);
    expect(button.props.icon.props["data-testid"]).toBe("action-spinner");
    expect(
      findElements(view, (element) => element.props["data-testid"] === "idle-icon")
    ).toHaveLength(0);
  });

  it("runs the action when the button is clicked, awaiting nothing", () => {
    const onAction = vi.fn().mockResolvedValue(undefined);
    const view = ActionButtonSection(makeProps({ onAction }));

    getByTestId(view, "action-button").props.onClick();

    expect(onAction).toHaveBeenCalledTimes(1);
  });
});
