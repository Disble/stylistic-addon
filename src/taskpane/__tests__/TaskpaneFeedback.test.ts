import * as React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import {
  acceptResultsPanelSuggestion,
  getResultsPanelState,
  rejectResultsPanelSuggestion,
  resetResultsPanelState,
  setResultsPanelData,
  setResultsPanelFeedbackComment,
  toggleResultsPanelFeedback,
} from "../ResultsPanelStore";
import { resetTaskpaneShellState } from "../TaskpaneShellStore";
import { ResultSuggestionCard } from "../components/ResultSuggestionCard";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Builds panel dependencies with resolved doubles, letting a test override any of them. */
function createResultsPanelDeps(overrides: Partial<ResultsPanelDeps> = {}): ResultsPanelDeps {
  return {
    navigateToText: vi.fn().mockResolvedValue({ status: "navigated" }),
    discardSuggestions: vi.fn().mockResolvedValue([]),
    reinstateSuggestions: vi.fn().mockResolvedValue(undefined),
    acceptSuggestion: vi.fn().mockResolvedValue({
      status: "accepted",
      trackedChangesAffected: 2,
      commentDeleted: true,
      pendingAfter: {
        pendingStylisticArtifacts: 1,
        hasPendingStylisticArtifacts: true,
        trackChangesActive: true,
      },
      documentState: "pending-review",
      feedbackStatus: "sent",
      taskpaneState: {
        documentState: "pending-review",
        showDisableTrackChangesCta: false,
        showCleanupSection: false,
      },
    }),
    rejectSuggestion: vi.fn().mockResolvedValue({
      status: "rejected",
      trackedChangesAffected: 2,
      commentDeleted: true,
      pendingAfter: {
        pendingStylisticArtifacts: 1,
        hasPendingStylisticArtifacts: true,
        trackChangesActive: true,
      },
      documentState: "pending-review",
      feedbackStatus: "sent",
      taskpaneState: {
        documentState: "pending-review",
        showDisableTrackChangesCta: false,
        showCleanupSection: false,
      },
    }),
    ...overrides,
  };
}

/** Fills the panel with one applied or not-applied suggestion for the feedback tests. */
function seedResultsPanel(deps: ResultsPanelDeps, failed = false) {
  const suggestion = makeSuggestion({ id: failed ? "s-fail" : "s-1" });
  setResultsPanelData(
    [suggestion],
    {
      successCount: failed ? 0 : 1,
      failedSuggestions: failed
        ? [
            {
              suggestion,
              reason: "not-found",
              message: "Anchor no encontrado en el contexto",
            },
          ]
        : [],
      pendingAfter: {
        pendingStylisticArtifacts: failed ? 0 : 1,
        hasPendingStylisticArtifacts: !failed,
        trackChangesActive: !failed,
      },
      documentState: failed ? "idle" : "pending-review",
      trackChangesActivatedForBatch: !failed,
      pendingComments: [],
    },
    [],
    false,
    deps
  );
  return suggestion;
}

/** Renders the markup of one card of the panel, failing the test when the card is missing. */
function renderCardMarkup(cardId: string): string {
  const card = getResultsPanelState().cards.find((entry) => entry.suggestion.id === cardId);
  if (!card) {
    throw new Error(`Missing card: ${cardId}`);
  }

  return renderToStaticMarkup(
    React.createElement(ResultSuggestionCard, {
      card,
      onAccept: async () => {},
      onDiscard: () => {},
      onFeedbackCommentChange: () => {},
      onNavigate: async () => {},
      onReject: async () => {},
      onToggleFeedback: () => {},
    })
  );
}

describe("taskpane feedback controls", () => {
  beforeEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  it("renders a feedback toggle button for each non-failed suggestion", () => {
    seedResultsPanel(createResultsPanelDeps());

    const markup = renderCardMarkup("s-1");

    expect(markup).toContain('data-testid="card-feedback-toggle"');
    expect(markup).toContain('aria-label="Dejar feedback"');
    expect(markup).not.toContain('data-testid="card-feedback-textarea"');
  });

  it("renders the feedback textarea when the accordion is open", () => {
    const deps = createResultsPanelDeps();
    const suggestion = seedResultsPanel(deps);
    toggleResultsPanelFeedback(suggestion.id);

    const markup = renderCardMarkup("s-1");

    expect(markup).toContain('data-testid="card-feedback-textarea"');
    expect(markup).toContain('aria-label="Cerrar feedback"');
  });

  it("omits feedback controls for failed suggestions", () => {
    seedResultsPanel(createResultsPanelDeps(), true);

    const markup = renderCardMarkup("s-fail");

    expect(markup).not.toContain('data-testid="card-feedback-toggle"');
    expect(markup).not.toContain('data-testid="card-feedback-textarea"');
  });

  it("toggles the feedback accordion state when requested", () => {
    seedResultsPanel(createResultsPanelDeps());

    expect(getResultsPanelState().cards[0].feedbackOpen).toBe(false);
    toggleResultsPanelFeedback("s-1");
    expect(getResultsPanelState().cards[0].feedbackOpen).toBe(true);
    toggleResultsPanelFeedback("s-1");
    expect(getResultsPanelState().cards[0].feedbackOpen).toBe(false);
  });

  it("omits empty textarea comments from accept resolution payloads", async () => {
    const deps = createResultsPanelDeps();
    const suggestion = seedResultsPanel(deps);

    setResultsPanelFeedbackComment(suggestion.id, "   ");
    await acceptResultsPanelSuggestion(suggestion.id);

    expect(deps.acceptSuggestion).toHaveBeenCalledWith(suggestion, undefined);
  });

  it("includes non-empty textarea comments in accept resolution payloads", async () => {
    const deps = createResultsPanelDeps();
    const suggestion = seedResultsPanel(deps);

    setResultsPanelFeedbackComment(suggestion.id, "Muy buen cambio");
    await acceptResultsPanelSuggestion(suggestion.id);

    expect(deps.acceptSuggestion).toHaveBeenCalledWith(suggestion, "Muy buen cambio");
  });

  it("includes non-empty textarea comments in reject resolution payloads", async () => {
    const deps = createResultsPanelDeps();
    const suggestion = seedResultsPanel(deps);

    setResultsPanelFeedbackComment(suggestion.id, "No me convence");
    await rejectResultsPanelSuggestion(suggestion.id);

    expect(deps.rejectSuggestion).toHaveBeenCalledWith(suggestion, "No me convence");
  });
});
