import { describe, expect, it, vi } from "vitest";
import { findElements, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../CorrectionInstructionsSection.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useCorrectionInstructionsSectionStyles: () => styleSlots() };
});

import { CorrectionInstructionsSection } from "../CorrectionInstructionsSection";
import type { CorrectionInstructionsSectionProps } from "../CorrectionInstructionsSection.types";

/** Builds the section props with a spy for the change callback. */
function makeProps(overrides: Partial<CorrectionInstructionsSectionProps> = {}) {
  const onChange = vi.fn();
  const props: CorrectionInstructionsSectionProps = {
    value: "Usa voseo.",
    maxLength: 100,
    isDisabled: false,
    isLoading: false,
    onChange,
    ...overrides,
  };
  return { props, onChange };
}

/** Finds the spinner shown while the stored instructions load. */
function findLoadingSpinner(view: unknown) {
  return findElements(view, (element) => element.props["aria-label"] === "Cargando instrucciones");
}

describe("CorrectionInstructionsSection", () => {
  it("renders the textarea with the draft, the limit and the live counter", () => {
    const view = CorrectionInstructionsSection(makeProps().props);
    const textarea = getByTestId(view, "correction-instructions-textarea");
    const counter = getByTestId(view, "correction-instructions-counter");

    expect(textarea.props.value).toBe("Usa voseo.");
    expect(textarea.props.maxLength).toBe(100);
    expect(textarea.props.disabled).toBe(false);
    expect(counter.props.children).toBe("10 / 100");
    expect(counter.props.className).toBe("counter");
  });

  it("highlights the counter once the draft reaches the limit", () => {
    const view = CorrectionInstructionsSection(makeProps({ value: "x".repeat(100) }).props);

    expect(getByTestId(view, "correction-instructions-counter").props.className).toBe(
      "counter counterLimit"
    );
  });

  it("disables the textarea while the form is locked", () => {
    const view = CorrectionInstructionsSection(makeProps({ isDisabled: true }).props);

    expect(getByTestId(view, "correction-instructions-textarea").props.disabled).toBe(true);
  });

  it("shows a loading spinner only while the instructions load", () => {
    const loading = CorrectionInstructionsSection(makeProps({ isLoading: true }).props);
    const idle = CorrectionInstructionsSection(makeProps().props);

    expect(findLoadingSpinner(loading)).toHaveLength(1);
    expect(findLoadingSpinner(idle)).toHaveLength(0);
  });

  it("reports the text the author types", () => {
    const { props, onChange } = makeProps();
    const textarea = getByTestId(
      CorrectionInstructionsSection(props),
      "correction-instructions-textarea"
    );

    textarea.props.onChange({}, { value: "Otra instrucción" });

    expect(onChange).toHaveBeenCalledWith("Otra instrucción");
  });
});
