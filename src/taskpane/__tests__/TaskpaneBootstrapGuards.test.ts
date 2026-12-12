import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import {
  handleCleanup,
  handleDisableTrackChanges,
  refreshCleanupVisibility,
} from "../TaskpaneBootstrap";
import type { TaskpaneBootstrapRuntime } from "../TaskpaneBootstrap";
import {
  getTaskpaneShellState,
  resetTaskpaneShellState,
  setTaskpaneCleanupLoading,
  setTaskpaneDisableTrackChangesLoading,
} from "../TaskpaneShellStore";

/** Builds a bootstrap runtime whose document port and mediator are the given doubles. */
function makeRuntime(doubles: {
  documentPort?: Record<string, unknown>;
  reviewSessionMediator?: Record<string, unknown>;
}): TaskpaneBootstrapRuntime {
  return {
    documentPort: doubles.documentPort ?? {},
    reviewSessionMediator: doubles.reviewSessionMediator ?? {},
  } as unknown as TaskpaneBootstrapRuntime;
}

describe("taskpane bootstrap guards and failures", () => {
  beforeEach(() => {
    resetTaskpaneShellState();
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    resetTaskpaneShellState();
  });

  it("keeps the cleanup button as it was and warns when the document cannot be inspected", async () => {
    const getCleanupPreview = vi.fn().mockRejectedValue(new Error("Word no responde"));

    await refreshCleanupVisibility(makeRuntime({ documentPort: { getCleanupPreview } }));

    expect(getTaskpaneShellState().cleanupVisible).toBe(false);
    expect(console.warn).toHaveBeenCalledOnce();
  });

  it("ignores a cleanup click while a cleanup is already running", async () => {
    const cleanupResolvedComments = vi.fn();
    setTaskpaneCleanupLoading(true);

    await handleCleanup(makeRuntime({ documentPort: { cleanupResolvedComments } }));

    expect(cleanupResolvedComments).not.toHaveBeenCalled();
    expect(getTaskpaneShellState().isCleanupLoading).toBe(true);
  });

  it("shows the translated error and releases the button when the cleanup fails", async () => {
    const failure = Object.assign(new Error("raw"), { code: "AccessDenied" });
    const cleanupResolvedComments = vi.fn().mockRejectedValue(failure);

    await handleCleanup(makeRuntime({ documentPort: { cleanupResolvedComments } }));

    expect(getTaskpaneShellState().status).toMatchObject({
      message: "El documento está protegido o es de solo lectura.",
      type: "error",
      visible: true,
    });
    expect(getTaskpaneShellState().isCleanupLoading).toBe(false);
  });

  it("ignores a disable Track Changes click while one is already running", async () => {
    const disableTrackChanges = vi.fn();
    setTaskpaneDisableTrackChangesLoading(true);

    await handleDisableTrackChanges(
      makeRuntime({ reviewSessionMediator: { disableTrackChanges } })
    );

    expect(disableTrackChanges).not.toHaveBeenCalled();
    expect(getTaskpaneShellState().isDisableTrackChangesLoading).toBe(true);
  });

  it("shows the error and releases the button when disabling Track Changes fails", async () => {
    const disableTrackChanges = vi.fn().mockRejectedValue(new Error("no se pudo"));

    await handleDisableTrackChanges(
      makeRuntime({ reviewSessionMediator: { disableTrackChanges } })
    );

    expect(getTaskpaneShellState().status).toMatchObject({
      message: "no se pudo",
      type: "error",
      visible: true,
    });
    expect(getTaskpaneShellState().isDisableTrackChangesLoading).toBe(false);
  });
});
