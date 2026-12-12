import { describe, expect, it, vi } from "vitest";
import { findElements, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisProfileSection.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisProfileSectionStyles: () => styleSlots() };
});

import { AnalysisProfileSection } from "../AnalysisProfileSection";
import type { AnalysisProfileSectionProps } from "../AnalysisProfileSection.types";

/** Profile options the selector offers in these tests. */
const OPTIONS: AnalysisProfileSectionProps["options"] = [
  { value: "general", label: "General" },
  { value: "ensayo-academico", label: "Ensayo académico" },
];

/** Builds the section props with a spy for the change callback. */
function makeProps(overrides: Partial<AnalysisProfileSectionProps> = {}) {
  const onGeneroChange = vi.fn();
  const props: AnalysisProfileSectionProps = {
    isDisabled: false,
    onGeneroChange,
    options: OPTIONS,
    selectedGenero: "ensayo-academico",
    ...overrides,
  };
  return { props, onGeneroChange };
}

describe("AnalysisProfileSection", () => {
  it("shows the label of the selected profile and lists every option", () => {
    const view = AnalysisProfileSection(makeProps().props);
    const dropdown = getByTestId(view, "profile-dropdown");

    expect(view.props.className).toBe("root");
    expect(dropdown.props.value).toBe("Ensayo académico");
    expect(dropdown.props.selectedOptions).toEqual(["ensayo-academico"]);
    expect(dropdown.props.className).toBe("dropdown");
    expect(
      findElements(view, (element) => element.key !== null).map((option) => option.props.children)
    ).toEqual(["General", "Ensayo académico"]);
  });

  it("shows an empty value when the selected profile is not among the options", () => {
    const view = AnalysisProfileSection(makeProps({ options: [OPTIONS[0]] }).props);

    expect(getByTestId(view, "profile-dropdown").props.value).toBe("");
  });

  it("disables the dropdown while the form is locked", () => {
    const view = AnalysisProfileSection(makeProps({ isDisabled: true }).props);

    expect(getByTestId(view, "profile-dropdown").props.disabled).toBe(true);
  });

  it("reports the profile the author picks", () => {
    const { props, onGeneroChange } = makeProps();
    const dropdown = getByTestId(AnalysisProfileSection(props), "profile-dropdown");

    dropdown.props.onOptionSelect({}, { optionValue: "general" });

    expect(onGeneroChange).toHaveBeenCalledWith("general");
  });

  it("ignores a selection that is not one of the options", () => {
    const { props, onGeneroChange } = makeProps();
    const dropdown = getByTestId(AnalysisProfileSection(props), "profile-dropdown");

    dropdown.props.onOptionSelect({}, { optionValue: "desconocido" });

    expect(onGeneroChange).not.toHaveBeenCalled();
  });
});
