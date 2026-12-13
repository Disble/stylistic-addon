import * as React from "react";
import { AnalysisErrorState } from "../AnalysisErrorState";
import { AnalysisProgressHero } from "../AnalysisProgressHero";
import { AnalyzeSection } from "../AnalyzeSection";
import { CleanupSection } from "../CleanupSection";
import { DisableTrackChangesSection } from "../DisableTrackChangesSection";
import { HeroEmptyState } from "../HeroEmptyState";
import { ResultsPanel } from "../ResultsPanel";
import { ReviewRestoringSkeleton } from "../ReviewRestoringSkeleton";
import { SelectionPreview, useSelectionPreview } from "../SelectionPreview";
import { SettingsToolbar } from "../SettingsToolbar";
import { SettingsView } from "../SettingsView";
import { StatusBar } from "../StatusBar";
import { closeReview } from "../../TaskpaneReviewClosing";
import type { AppProps } from "./App.types";
import { useApp, useAppClasses } from "./App.hooks";

/**
 * React shell for the taskpane.
 *
 * Picks one of five workflow surfaces based on shell state:
 * - `isRestoringReview` → `ReviewRestoringSkeleton` while the saved review is read on open
 * - `isIdle` → `HeroEmptyState` with the analyze CTA
 * - `isHeroProgress` → `AnalysisProgressHero` while analyzing, with or without earlier cards
 * - `isHeroError` → `AnalysisErrorState` when an analysis attempt failed
 * - otherwise → analyze CTA + results list
 *
 * Preserves the legacy `#app-body` DOM anchor so `taskpane.css` can keep owning the
 * outer flex layout (height chain + padding) without a port through Griffel.
 */
export function App({
  onAnalyze,
  onRetryAnalysis,
  onCancelAnalysis,
  onRetryAnalysisQuery,
  onCleanup,
  onDisableTrackChanges,
  loadPreferences,
  savePreferences,
  onHasPendingReviewMemory,
  onClearReviewMemory,
  onMount,
}: AppProps): React.JSX.Element {
  const {
    shellState,
    viewState,
    idleStatusMessage,
    isReviewFinished,
    surface,
    handleOpenSettings,
    handleCloseSettings,
  } = useApp(onMount);
  const classes = useAppClasses();
  const selectionPreview = useSelectionPreview();

  if (viewState.view === "settings") {
    return (
      <main id="app-body">
        <SettingsView
          loadPreferences={loadPreferences}
          onBack={handleCloseSettings}
          onClearReviewMemory={onClearReviewMemory}
          onHasPendingReviewMemory={onHasPendingReviewMemory}
          savePreferences={savePreferences}
        />
      </main>
    );
  }

  const analyzeSection = (
    <AnalyzeSection isLoading={shellState.isAnalyzeLoading} onAnalyze={onAnalyze} />
  );
  const selectionPreviewSection = <SelectionPreview {...selectionPreview} />;

  const surfaces = {
    restoring: <ReviewRestoringSkeleton />,
    idle: (
      <HeroEmptyState statusMessage={idleStatusMessage}>
        {analyzeSection}
        {selectionPreviewSection}
      </HeroEmptyState>
    ),
    error: (
      <AnalysisErrorState
        error={shellState.analysisError}
        onRetryAnalysis={onRetryAnalysis}
        onRetryAnalysisQuery={onRetryAnalysisQuery}
      >
        {selectionPreviewSection}
      </AnalysisErrorState>
    ),
    progress: (
      <AnalysisProgressHero
        loadPreferences={loadPreferences}
        onCancelAnalysis={onCancelAnalysis}
        onRetryAnalysisQuery={onRetryAnalysisQuery}
        progress={shellState.progress}
        waiting={shellState.waiting}
      />
    ),
    results: (
      <>
        {analyzeSection}
        {selectionPreviewSection}
        <ResultsPanel />
      </>
    ),
  };

  return (
    <main id="app-body">
      <div className={classes.workflow}>
        {surfaces[surface]}
        <CleanupSection
          isLoading={shellState.isCleanupLoading}
          isVisible={shellState.cleanupVisible}
          onCleanup={onCleanup}
        />
        <DisableTrackChangesSection
          isLoading={shellState.isDisableTrackChangesLoading}
          isVisible={shellState.disableTrackChangesCtaVisible}
          onDisableTrackChanges={onDisableTrackChanges}
        />
        <StatusBar status={shellState.status} />
      </div>
      <div className={classes.toolbar}>
        <SettingsToolbar
          isReviewFinished={isReviewFinished}
          onCloseReview={() => {
            void closeReview(onClearReviewMemory);
          }}
          onOpenSettings={handleOpenSettings}
        />
      </div>
    </main>
  );
}
