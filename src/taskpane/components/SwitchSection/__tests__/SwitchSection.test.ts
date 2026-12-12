import { describe, expect, it, vi } from "vitest";
import { getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../SwitchSection.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useSwitchSectionStyles: () => styleSlots() };
});

import { SwitchSection } from "../SwitchSection";
import type { SwitchSectionProps } from "../SwitchSection.types";

/** Builds the switch props with a spy for the change callback. */
function makeProps(overrides: Partial<SwitchSectionProps> = {}) {
  const onChange = vi.fn();
  const props: SwitchSectionProps = {
    checked: true,
    hint: "Una pista",
    isDisabled: false,
    label: "Una opción",
    onChange,
    testId: "a-switch",
    ...overrides,
  };
  return { props, onChange };
}

describe("SwitchSection", () => {
  it("renders the switch with its label, hint, draft value and test id", () => {
    const view = SwitchSection(makeProps().props);
    const toggle = getByTestId(view, "a-switch");

    expect(view.props.className).toBe("root");
    expect(view.props.children.props.hint).toBe("Una pista");
    expect(toggle.props.label).toBe("Una opción");
    expect(toggle.props.checked).toBe(true);
    expect(toggle.props.disabled).toBe(false);
  });

  it("disables the switch while the form is locked", () => {
    const view = SwitchSection(makeProps({ isDisabled: true }).props);

    expect(getByTestId(view, "a-switch").props.disabled).toBe(true);
  });

  it("reports the new checked state when the author toggles it", () => {
    const { props, onChange } = makeProps();
    const toggle = getByTestId(SwitchSection(props), "a-switch");

    toggle.props.onChange({}, { checked: false });

    expect(onChange).toHaveBeenCalledWith(false);
  });
});
