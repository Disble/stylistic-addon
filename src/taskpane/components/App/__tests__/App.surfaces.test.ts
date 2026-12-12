import { beforeEach, describe, expect, it, vi } from "vitest";
import { renderHook } from "../../../__tests__/HookRuntimeTestHelper";
import { findElements, type AnyElement } from "../../../__tests__/ElementTreeTestHelper";

/** Mutable view model the mocked App hooks return, and the closing spy. */
const hooks = vi.hoisted(() => ({
  app: {} as Record<string, any>,
  closeReview: vi.fn(),
}));

vi.mock("../App.hooks", () => ({
  useApp: () => hooks.app,
  useAppClasses: () => ({ workflow: "workflow", toolbar: "toolbar" }),
}));

vi.mock("../../SelectionPreview", () => ({
  SelectionPreview: () => null,
  useSelectionPreview: () => ({ isVisible: true, charCount: 3, preview: "abc" }),
}));

vi.mock("../../../TaskpaneReviewClosing", () => ({ closeReview: hooks.closeReview }));

vi.mock("../../AnalysisErrorState", () => ({ AnalysisErrorState: () => null }));
vi.mock("../../AnalysisProgressHero", () => ({ AnalysisProgressHero: () => null }));
vi.mock("../../AnalyzeSection", () => ({ AnalyzeSection: () => null }));
vi.mock("../../CleanupSection", () => ({ CleanupSection: () => null }));
vi.mock("../../DisableTrackChangesSection", () => ({ DisableTrackChangesSection: () => null }));
vi.mock("../../HeroEmptyState", () => ({ HeroEmptyState: () => null }));
vi.mock("../../ResultsPanel", () => ({ ResultsPanel: () => null }));
vi.mock("../../ReviewRestoringSkeleton", () => ({ ReviewRestoringSkeleton: () => null }));
vi.mock("../../SettingsToolbar", () => ({ SettingsToolbar: () => null }));
vi.mock("../../SettingsView", () => ({ SettingsView: () => null }));
vi.mock("../../StatusBar", () => ({ StatusBar: () => null }));

import { AnalysisErrorState } from "../../AnalysisErrorState";
import { AnalysisProgressHero } from "../../AnalysisProgressHero";
import { AnalyzeSection } from "../../AnalyzeSection";
import { CleanupSection } from "../../CleanupSection";
import { DisableTrackChangesSection } from "../../DisableTrackChangesSection";
import { HeroEmptyState } from "../../HeroEmptyState";
import { ResultsPanel } from "../../ResultsPanel";
import { ReviewRestoringSkeleton } from "../../ReviewRestoringSkeleton";
import { SelectionPreview } from "../../SelectionPreview";
import { SettingsToolbar } from "../../SettingsToolbar";
import { SettingsView } from "../../SettingsView";
import { StatusBar } from "../../StatusBar";
import { App } from "../App";
import { REVIEW_CLOSED_MESSAGE } from "../App.constants";
import type { AppProps } from "../App.types";

/** Builds the App callbacks as spies. */
function makeProps(overrides: Partial<AppProps> = {}): AppProps {
  return {
    onAnalyze: vi.fn(),
    onRetryAnalysis: vi.fn(),
    onCancelAnalysis: vi.fn(),
    onRetryAnalysisQuery: vi.fn(),
    onCleanup: vi.fn(),
    onDisableTrackChanges: vi.fn(),
    loadPreferences: vi.fn(),
    savePreferences: vi.fn(),
    onHasPendingReviewMemory: vi.fn(),
    onClearReviewMemory: vi.fn(),
    ...overrides,
  };
}

/** Sets the mocked view model: the results state unless a test overrides surfaces. */
function setSurfaces(overrides: Record<string, unknown> = {}): void {
  hooks.app = {
    shellState: {
      isAnalyzeLoading: false,
      isCleanupLoading: false,
      cleanupVisible: true,
      isDisableTrackChangesLoading: true,
      disableTrackChangesCtaVisible: false,
      isReviewClosed: false,
      analysisError: { visible: false, message: "", retryKind: "full-retry" },
      progress: { visible: false },
      status: { visible: true, type: "success", message: "Listo" },
    },
    viewState: { view: "main" },
    isIdle: false,
    isRestoringReview: false,
    isReviewFinished: false,
    isHeroError: false,
    isHeroProgress: false,
    handleOpenSettings: vi.fn(),
    handleCloseSettings: vi.fn(),
    ...overrides,
  };
}

/** Renders the App through the hook runtime and returns its element tree. */
function render(props: AppProps): AnyElement {
  return renderHook(() => App(props)).result.current as AnyElement;
}

/** Finds the elements of the given component type in the tree. */
function ofType(tree: unknown, type: unknown): AnyElement[] {
  return findElements(tree, (element) => element.type === type);
}

describe("App surfaces", () => {
  beforeEach(() => {
    setSurfaces();
    hooks.closeReview.mockReset();
  });

  it("shows the settings view alone, wired to the preferences and the back handler", () => {
    setSurfaces({ viewState: { view: "settings" } });
    const props = makeProps();

    const tree = render(props);
    const [settings] = ofType(tree, SettingsView);

    expect(settings.props).toMatchObject({
      loadPreferences: props.loadPreferences,
      savePreferences: props.savePreferences,
      onClearReviewMemory: props.onClearReviewMemory,
      onHasPendingReviewMemory: props.onHasPendingReviewMemory,
      onBack: hooks.app.handleCloseSettings,
    });
    expect(ofType(tree, StatusBar)).toHaveLength(0);
    expect(ofType(tree, ResultsPanel)).toHaveLength(0);
  });

  it("shows only the skeleton while the saved review is read", () => {
    setSurfaces({ isIdle: true, isRestoringReview: true });

    const tree = render(makeProps());

    expect(ofType(tree, ReviewRestoringSkeleton)).toHaveLength(1);
    expect(ofType(tree, HeroEmptyState)).toHaveLength(0);
  });

  it("shows the empty home with the analyze action and the selection when idle", () => {
    setSurfaces({ isIdle: true });
    const props = makeProps();

    const tree = render(props);
    const [home] = ofType(tree, HeroEmptyState);
    const [analyze] = ofType(tree, AnalyzeSection);

    expect(home.props.statusMessage).toBeUndefined();
    expect(analyze.props).toMatchObject({ isLoading: false, onAnalyze: props.onAnalyze });
    expect(ofType(tree, SelectionPreview)).toHaveLength(1);
    expect(ofType(tree, ResultsPanel)).toHaveLength(0);
  });

  it("tells the author when the review was closed", () => {
    setSurfaces({
      isIdle: true,
      shellState: { ...hooks.app.shellState, isReviewClosed: true },
    });

    const [home] = ofType(render(makeProps()), HeroEmptyState);

    expect(home.props.statusMessage).toBe(REVIEW_CLOSED_MESSAGE);
  });

  it("shows the error surface with both retries and the selection beside it", () => {
    setSurfaces({
      isHeroError: true,
      shellState: {
        ...hooks.app.shellState,
        analysisError: { visible: true, message: "Falló", retryKind: "retry-query" },
      },
    });
    const props = makeProps();

    const tree = render(props);
    const [error] = ofType(tree, AnalysisErrorState);

    expect(error.props).toMatchObject({
      error: { message: "Falló" },
      onRetryAnalysis: props.onRetryAnalysis,
      onRetryAnalysisQuery: props.onRetryAnalysisQuery,
    });
    expect(ofType(error, SelectionPreview)).toHaveLength(1);
    expect(ofType(tree, ResultsPanel)).toHaveLength(0);
  });

  it("shows the progress hero with cancel and retry-query wired", () => {
    setSurfaces({ isHeroProgress: true });
    const props = makeProps();

    const tree = render(props);
    const [hero] = ofType(tree, AnalysisProgressHero);

    expect(hero.props).toMatchObject({
      onCancelAnalysis: props.onCancelAnalysis,
      onRetryAnalysisQuery: props.onRetryAnalysisQuery,
      progress: hooks.app.shellState.progress,
    });
    expect(ofType(tree, ResultsPanel)).toHaveLength(0);
  });

  it("shows the analyze action, the selection and the results list otherwise", () => {
    const tree = render(makeProps());

    expect(ofType(tree, AnalyzeSection)).toHaveLength(1);
    expect(ofType(tree, SelectionPreview)).toHaveLength(1);
    expect(ofType(tree, ResultsPanel)).toHaveLength(1);
    expect(ofType(tree, HeroEmptyState)).toHaveLength(0);
  });

  it("always renders the cleanup, track-changes and status sections with the shell flags", () => {
    const props = makeProps();

    const tree = render(props);

    expect(ofType(tree, CleanupSection)[0].props).toMatchObject({
      isLoading: false,
      isVisible: true,
      onCleanup: props.onCleanup,
    });
    expect(ofType(tree, DisableTrackChangesSection)[0].props).toMatchObject({
      isLoading: true,
      isVisible: false,
      onDisableTrackChanges: props.onDisableTrackChanges,
    });
    expect(ofType(tree, StatusBar)[0].props.status).toBe(hooks.app.shellState.status);
  });

  it("wires the toolbar to settings and to closing the review", () => {
    setSurfaces({ isReviewFinished: true });
    const props = makeProps();

    const [toolbar] = ofType(render(props), SettingsToolbar);
    toolbar.props.onCloseReview();

    expect(toolbar.props.isReviewFinished).toBe(true);
    expect(toolbar.props.onOpenSettings).toBe(hooks.app.handleOpenSettings);
    expect(hooks.closeReview).toHaveBeenCalledWith(props.onClearReviewMemory);
  });

  it("calls onMount once the shell is mounted, and works without it", () => {
    const onMount = vi.fn();

    render(makeProps({ onMount }));
    render(makeProps());

    expect(onMount).toHaveBeenCalledTimes(1);
  });
});
