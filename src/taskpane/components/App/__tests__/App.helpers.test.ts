import { describe, expect, it } from "vitest";

import { INITIAL_TASKPANE_SHELL_STATE } from "../../../TaskpaneShellStore";
import type { TaskpaneShellState } from "../../../TaskpaneShellStore";
import { resolveAppSurfaces } from "../App.helpers";

/** Builds a shell state from the initial one with the given overrides. */
function shell(overrides: Partial<TaskpaneShellState> = {}): TaskpaneShellState {
  return { ...INITIAL_TASKPANE_SHELL_STATE, isRestoringReview: false, ...overrides };
}

/** Shell state fragment for a running analysis, reused across cases. */
const running = {
  isAnalyzeLoading: true,
  progress: { ...INITIAL_TASKPANE_SHELL_STATE.progress, visible: true },
};

describe("resolveAppSurfaces", () => {
  it("shows the full waiting screen for an analysis, with cards on screen or not", () => {
    expect(resolveAppSurfaces(shell(running), false).isHeroProgress).toBe(true);
    expect(resolveAppSurfaces(shell(running), true).isHeroProgress).toBe(true);
  });

  it("shows the waiting screen while the analysis is only starting", () => {
    expect(resolveAppSurfaces(shell({ isAnalyzeLoading: true }), true).isHeroProgress).toBe(true);
  });

  it("shows the idle hero only when nothing runs and no results are visible", () => {
    expect(resolveAppSurfaces(shell(), false).isIdle).toBe(true);
    expect(resolveAppSurfaces(shell(), true).isIdle).toBe(false);
    expect(resolveAppSurfaces(shell(running), false).isIdle).toBe(false);
  });

  it("shows the error screen only when no results are visible", () => {
    const failed = shell({
      analysisError: { message: "x", retryKind: "full-retry", visible: true },
    });

    expect(resolveAppSurfaces(failed, false).isHeroError).toBe(true);
    expect(resolveAppSurfaces(failed, true).isHeroError).toBe(false);
    expect(resolveAppSurfaces(failed, false).isHeroProgress).toBe(false);
  });

  it("opens on the restoring skeleton while the saved review is unread", () => {
    expect(resolveAppSurfaces(shell({ isRestoringReview: true }), false).isRestoringReview).toBe(
      true
    );
    expect(resolveAppSurfaces(shell(), false).isRestoringReview).toBe(false);
  });

  it("names the one surface to show, from the empty home to the results list", () => {
    const failed = shell({
      analysisError: { message: "x", retryKind: "full-retry", visible: true },
    });

    expect(resolveAppSurfaces(shell({ isRestoringReview: true }), false).surface).toBe("restoring");
    expect(resolveAppSurfaces(shell(), false).surface).toBe("idle");
    expect(resolveAppSurfaces(failed, false).surface).toBe("error");
    expect(resolveAppSurfaces(shell(running), true).surface).toBe("progress");
    expect(resolveAppSurfaces(shell(), true).surface).toBe("results");
  });
});
