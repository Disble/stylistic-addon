import * as React from "react";
import { describe, expect, it, vi } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { App } from "../App";
import type { AppProps } from "../App.types";

/** Builds the minimal valid App props with spy callbacks. */
function appProps(): AppProps {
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
  };
}

describe("App", () => {
  // Server rendering reads each store's initial state: the moment the pane opens.
  it("opens on a skeleton of the review instead of the empty home screen", () => {
    const markup = renderToStaticMarkup(React.createElement(App, appProps()));

    expect(markup).toContain('data-testid="review-restoring"');
    expect(markup).toContain('aria-label="Cargando la revisión guardada en el documento"');
    expect(markup).not.toContain('data-testid="hero-empty-state"');
  });
});
