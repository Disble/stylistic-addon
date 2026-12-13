import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  dismissResultsPanelStrip,
  getResultsPanelState,
  resetResultsPanelState,
  setResultsPanelData,
  showResultsPanelStrip,
} from "../ResultsPanelStore";
import type { ResultsPanelDeps } from "../SuggestionCardRenderer";
import { resetTaskpaneShellState } from "../TaskpaneShellStore";
import { makeSuggestion } from "./TaskpaneTestHelper";

/** Apply result of a batch that marked one suggestion. */
const APPLIED = {
  successCount: 1,
  failedSuggestions: [],
  pendingAfter: {
    pendingStylisticArtifacts: 1,
    hasPendingStylisticArtifacts: true,
    trackChangesActive: true,
  },
  documentState: "pending-review" as const,
  trackChangesActivatedForBatch: false,
  pendingComments: [],
};

describe("results panel summary strip", () => {
  beforeEach(() => {
    vi.useFakeTimers();
    resetResultsPanelState();
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetResultsPanelState();
    vi.useRealTimers();
  });

  it("shows the strip with how many changes were marked and the profile status", () => {
    showResultsPanelStrip(3, "pending");

    expect(getResultsPanelState().strip).toMatchObject({
      markedCount: 3,
      profile: "pending",
      isFolding: false,
    });
  });

  it("keeps the strip for about five seconds, then folds it away and removes it", () => {
    showResultsPanelStrip(3, "updated");

    vi.advanceTimersByTime(4_999);
    expect(getResultsPanelState().strip?.isFolding).toBe(false);

    vi.advanceTimersByTime(1);
    expect(getResultsPanelState().strip?.isFolding).toBe(true);

    vi.advanceTimersByTime(500);
    expect(getResultsPanelState().strip).toBeUndefined();
  });

  it("restarts the five seconds when a new strip replaces it, with a new id", () => {
    showResultsPanelStrip(1, "pending");
    const first = getResultsPanelState().strip?.id;
    vi.advanceTimersByTime(4_000);

    showResultsPanelStrip(2, "pending");
    vi.advanceTimersByTime(4_000);

    expect(getResultsPanelState().strip).toMatchObject({ markedCount: 2, isFolding: false });
    expect(getResultsPanelState().strip?.id).not.toBe(first);
  });

  it("dismisses on demand and leaves no timer behind", () => {
    showResultsPanelStrip(1, undefined);

    dismissResultsPanelStrip();

    expect(getResultsPanelState().strip).toBeUndefined();
    expect(vi.getTimerCount()).toBe(0);
  });

  it("goes away with the panel it belonged to", () => {
    showResultsPanelStrip(1, "pending");

    setResultsPanelData(
      [makeSuggestion({ id: "a" })],
      APPLIED,
      [],
      false,
      {} as unknown as ResultsPanelDeps
    );

    expect(getResultsPanelState().strip).toBeUndefined();
    expect(vi.getTimerCount()).toBe(0);
  });
});
