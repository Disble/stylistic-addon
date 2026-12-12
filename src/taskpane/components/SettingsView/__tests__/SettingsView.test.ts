import * as React from "react";
import { describe, expect, it, vi } from "vitest";
import type { AnalysisProfileSectionProps } from "../../AnalysisProfileSection";
import type { ApplyFailureReportingSectionProps } from "../../ApplyFailureReportingSection";
import type { CorrectionInstructionsSectionProps } from "../../CorrectionInstructionsSection";
import type { ReviewMemorySectionProps } from "../../ReviewMemorySection";
import type { SettingsSaveBarProps } from "../../SettingsSaveBar";
import type { WordCommentsSectionProps } from "../../WordCommentsSection";
import { SettingsView } from "../SettingsView";
import { useSettingsView } from "../SettingsView.hooks";
import type { SettingsViewState } from "../SettingsView.types";

vi.mock("../../AnalysisProfileSection", () => ({
  AnalysisProfileSection: (props: AnalysisProfileSectionProps) =>
    React.createElement("analysis-profile-section", props),
}));

vi.mock("../../CorrectionInstructionsSection", () => ({
  CorrectionInstructionsSection: (props: CorrectionInstructionsSectionProps) =>
    React.createElement("correction-instructions-section", props),
}));

vi.mock("../../ApplyFailureReportingSection", () => ({
  ApplyFailureReportingSection: (props: ApplyFailureReportingSectionProps) =>
    React.createElement("apply-failure-reporting-section", props),
}));

vi.mock("../../WordCommentsSection", () => ({
  WordCommentsSection: (props: WordCommentsSectionProps) =>
    React.createElement("word-comments-section", props),
}));

vi.mock("../../ReviewMemorySection", () => ({
  ReviewMemorySection: (props: ReviewMemorySectionProps) =>
    React.createElement("review-memory-section", props),
}));

vi.mock("../../SettingsSaveBar", () => ({
  SettingsSaveBar: (props: SettingsSaveBarProps) => React.createElement("settings-save-bar", props),
}));

vi.mock("../SettingsView.hooks", () => ({
  useSettingsView: vi.fn(),
}));

/** Tuple of the three section elements rendered in the settings body. */
type BodyChildren = readonly [
  React.ReactElement<AnalysisProfileSectionProps>,
  React.ReactElement<CorrectionInstructionsSectionProps>,
  React.ReactElement<ApplyFailureReportingSectionProps>,
  React.ReactElement<WordCommentsSectionProps>,
  React.ReactElement<ReviewMemorySectionProps>,
  React.ReactElement<SettingsSaveBarProps>,
];

/** Extracts the settings body section elements from the rendered view. */
function getBodyChildren(element: React.ReactElement): BodyChildren {
  const body = React.Children.toArray(element.props.children)[1] as React.ReactElement<{
    children?: React.ReactNode;
  }>;
  const children = React.Children.toArray(body.props.children);
  if (children.length !== 6) {
    throw new Error(`Expected 6 settings body children, received ${children.length}.`);
  }

  return [
    children[0] as React.ReactElement<AnalysisProfileSectionProps>,
    children[1] as React.ReactElement<CorrectionInstructionsSectionProps>,
    children[2] as React.ReactElement<ApplyFailureReportingSectionProps>,
    children[3] as React.ReactElement<WordCommentsSectionProps>,
    children[4] as React.ReactElement<ReviewMemorySectionProps>,
    children[5] as React.ReactElement<SettingsSaveBarProps>,
  ];
}

/** Builds a settings view state with defaults overridden by the given fields. */
function makeState(overrides: Partial<SettingsViewState> = {}): SettingsViewState {
  return {
    classes: {
      root: "root",
      header: "header",
      backButton: "backButton",
      title: "title",
      body: "body",
    },
    analysisProfileOptions: [{ value: "general", label: "General" }],
    isFormDisabled: false,
    profileDraft: "general",
    onProfileChange: vi.fn(),
    correctionInstructionsDraft: "",
    correctionInstructionsMaxLength: 4000,
    isLoadingPreferences: false,
    onCorrectionInstructionsChange: vi.fn(),
    reportApplyFailuresDraft: true,
    onReportApplyFailuresChange: vi.fn(),
    insertWordCommentsDraft: true,
    onInsertWordCommentsChange: vi.fn(),
    isDirty: false,
    isSaving: false,
    saveError: undefined,
    onSave: vi.fn(),
    ...overrides,
  };
}

/** No-op callback props shared by the view tests. */
const NOOP_PROPS = {
  onBack: vi.fn(),
  loadPreferences: vi.fn(),
  savePreferences: vi.fn(),
  onHasPendingReviewMemory: vi.fn(),
  onClearReviewMemory: vi.fn(),
};

describe("SettingsView", () => {
  it("propagates the analysis-profile draft and disabled flag to the selector", () => {
    vi.mocked(useSettingsView).mockReturnValue(
      makeState({ isFormDisabled: true, profileDraft: "general" })
    );

    const view = SettingsView(NOOP_PROPS);
    const [profile] = getBodyChildren(view);

    expect(profile.props.selectedGenero).toBe("general");
    expect(profile.props.isDisabled).toBe(true);
  });

  it("propagates the correction-instructions draft and max length to the section", () => {
    vi.mocked(useSettingsView).mockReturnValue(
      makeState({
        correctionInstructionsDraft: "Vigilá X.",
        correctionInstructionsMaxLength: 4000,
        isLoadingPreferences: true,
      })
    );

    const view = SettingsView(NOOP_PROPS);
    const [, instructions] = getBodyChildren(view);

    expect(instructions.props.value).toBe("Vigilá X.");
    expect(instructions.props.maxLength).toBe(4000);
    expect(instructions.props.isLoading).toBe(true);
    expect(instructions.props.isDisabled).toBe(true);
  });

  it("propagates the apply-failure reporting draft and disabled flag to its switch", () => {
    const onReportApplyFailuresChange = vi.fn();
    vi.mocked(useSettingsView).mockReturnValue(
      makeState({
        isFormDisabled: true,
        reportApplyFailuresDraft: false,
        onReportApplyFailuresChange,
      })
    );

    const view = SettingsView(NOOP_PROPS);
    const [, , reporting] = getBodyChildren(view);

    expect(reporting.props.checked).toBe(false);
    expect(reporting.props.isDisabled).toBe(true);
    expect(reporting.props.onChange).toBe(onReportApplyFailuresChange);
  });

  it("propagates the Word comments draft and disabled flag to its switch", () => {
    const onInsertWordCommentsChange = vi.fn();
    vi.mocked(useSettingsView).mockReturnValue(
      makeState({
        isFormDisabled: true,
        insertWordCommentsDraft: false,
        onInsertWordCommentsChange,
      })
    );

    const [, , , wordComments] = getBodyChildren(SettingsView(NOOP_PROPS));

    expect(wordComments.props.checked).toBe(false);
    expect(wordComments.props.isDisabled).toBe(true);
    expect(wordComments.props.onChange).toBe(onInsertWordCommentsChange);
  });

  it("passes the review-memory actions and the disabled flag to its section", () => {
    const onHasPendingReviewMemory = vi.fn();
    const onClearReviewMemory = vi.fn();
    vi.mocked(useSettingsView).mockReturnValue(makeState({ isFormDisabled: true }));

    const view = SettingsView({ ...NOOP_PROPS, onHasPendingReviewMemory, onClearReviewMemory });
    const [, , , , reviewMemory] = getBodyChildren(view);

    expect(reviewMemory.props.isDisabled).toBe(true);
    expect(reviewMemory.props.onHasPending).toBe(onHasPendingReviewMemory);
    expect(reviewMemory.props.onClear).toBe(onClearReviewMemory);
  });

  it("keeps the review-memory action enabled when no analysis is running", () => {
    vi.mocked(useSettingsView).mockReturnValue(makeState({ isFormDisabled: false }));

    const [, , , , reviewMemory] = getBodyChildren(SettingsView(NOOP_PROPS));

    expect(reviewMemory.props.isDisabled).toBe(false);
  });

  it("disables the save bar when there are no pending changes", () => {
    vi.mocked(useSettingsView).mockReturnValue(makeState({ isDirty: false }));

    const view = SettingsView(NOOP_PROPS);
    const [, , , , , saveBar] = getBodyChildren(view);

    expect(saveBar.props.isDirty).toBe(false);
  });

  it("treats the form as not-dirty while disabled by an active analysis run", () => {
    vi.mocked(useSettingsView).mockReturnValue(makeState({ isDirty: true, isFormDisabled: true }));

    const view = SettingsView(NOOP_PROPS);
    const [, , , , , saveBar] = getBodyChildren(view);

    expect(saveBar.props.isDirty).toBe(false);
  });

  it("forwards the save error to the save bar", () => {
    vi.mocked(useSettingsView).mockReturnValue(
      makeState({ isDirty: true, saveError: "No se pudo guardar." })
    );

    const view = SettingsView(NOOP_PROPS);
    const [, , , , , saveBar] = getBodyChildren(view);

    expect(saveBar.props.saveError).toBe("No se pudo guardar.");
  });
});
