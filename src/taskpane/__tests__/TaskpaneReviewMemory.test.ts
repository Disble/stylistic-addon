import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { ReviewLedger } from "../../domain/review/ReviewLedger";
import {
  createOffice,
  createTaskpaneDocument,
  deferred,
  getTaskpaneMocks,
  getTaskpaneReactMocks,
  makeSuggestion,
  resetTaskpaneHarness,
  teardownTaskpaneHarness,
} from "./TaskpaneTestHelper";
import {
  flushTaskpaneWork,
  getRenderedAppProps,
  importTaskpaneRuntime,
} from "./TaskpaneRuntimeTestHelper";

/** Builds a ledger snapshot holding one pending entry per given suggestion id. */
function snapshotWith(...ids: string[]) {
  return ReviewLedger.empty()
    .recordAnalysis({
      analysisId: "a1",
      isSelection: false,
      recordedAt: "2026-12-08T09:00:00.000Z",
      suggestions: ids.map((id) => makeSuggestion({ id })),
      failures: [],
    })
    .toSnapshot();
}

describe("taskpane review memory handlers", () => {
  const mocks = getTaskpaneMocks();
  const reactMocks = getTaskpaneReactMocks();

  beforeEach(() => {
    resetTaskpaneHarness();
    vi.spyOn(console, "warn").mockImplementation(() => {});
    vi.spyOn(console, "error").mockImplementation(() => {});
    const officeHarness = createOffice();
    (globalThis as any).document = createTaskpaneDocument();
    (globalThis as any).Office = officeHarness.office;
    (globalThis as any).triggerReady = officeHarness.triggerReady;
  });

  afterEach(() => {
    vi.restoreAllMocks();
    teardownTaskpaneHarness();
  });

  async function openTaskpane() {
    await importTaskpaneRuntime();
    (globalThis as any).triggerReady({ host: "Word" });
    await flushTaskpaneWork(40);
    return getRenderedAppProps(reactMocks);
  }

  it("hands the App a pending check backed by the ledger", async () => {
    mocks.ledgerLoad.mockResolvedValue({ status: "loaded", snapshot: snapshotWith("s1") });
    mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["s1"]));
    const appProps = await openTaskpane();

    await expect(appProps.onHasPendingReviewMemory()).resolves.toBe(true);
  });

  it("reports nothing pending when the ledger is empty", async () => {
    const appProps = await openTaskpane();

    await expect(appProps.onHasPendingReviewMemory()).resolves.toBe(false);
  });

  it("clears only the ledger part and reports it was removed", async () => {
    const appProps = await openTaskpane();

    await expect(appProps.onClearReviewMemory()).resolves.toBe(true);

    expect(mocks.ledgerClear).toHaveBeenCalledOnce();
    expect(mocks.ledgerSave).not.toHaveBeenCalled();
    expect(mocks.cleanupResolvedComments).not.toHaveBeenCalled();
  });

  it("refuses to clear the memory while an analysis is running", async () => {
    const running = deferred<void>();
    mocks.run.mockImplementationOnce(async () => {
      await running.promise;
    });
    const appProps = await openTaskpane();
    const analysis = appProps.onAnalyze();
    await flushTaskpaneWork();

    await expect(appProps.onClearReviewMemory()).resolves.toBe(false);
    expect(mocks.ledgerClear).not.toHaveBeenCalled();

    running.resolve();
    await analysis;
    await expect(appProps.onClearReviewMemory()).resolves.toBe(true);
  });

  it("reports failure when the ledger could not be removed", async () => {
    mocks.ledgerClear.mockRejectedValue(new Error("no part"));
    const appProps = await openTaskpane();

    await expect(appProps.onClearReviewMemory()).resolves.toBe(false);
  });
  describe("with a review on screen", () => {
    async function openWithCards() {
      mocks.ledgerLoad.mockResolvedValue({ status: "loaded", snapshot: snapshotWith("s1", "s2") });
      mocks.getPendingSuggestionIds.mockResolvedValue(new Set(["s1", "s2"]));
      const runtime = await importTaskpaneRuntime();
      (globalThis as any).triggerReady({ host: "Word" });
      await flushTaskpaneWork(40);
      expect(runtime.getResultsPanelState().cards).toHaveLength(2);
      const { closeReview } = await import("../TaskpaneReviewClosing");
      return { runtime, appProps: getRenderedAppProps(reactMocks), closeReview };
    }

    it("clears the cards on screen together with the memory", async () => {
      const { runtime, appProps } = await openWithCards();

      await expect(appProps.onClearReviewMemory()).resolves.toBe(true);

      expect(mocks.ledgerClear).toHaveBeenCalledOnce();
      expect(runtime.getResultsPanelState().cards).toEqual([]);
      expect(runtime.getResultsPanelState().visible).toBe(false);
    });

    it("keeps the cards when the memory could not be removed", async () => {
      mocks.ledgerClear.mockRejectedValue(new Error("no part"));
      const { runtime, appProps } = await openWithCards();

      await expect(appProps.onClearReviewMemory()).resolves.toBe(false);

      expect(runtime.getResultsPanelState().cards).toHaveLength(2);
      expect(runtime.getResultsPanelState().visible).toBe(true);
    });

    it("keeps the cards when the clear is refused because an analysis is running", async () => {
      const running = deferred<void>();
      const { runtime, appProps } = await openWithCards();
      mocks.run.mockImplementationOnce(async () => {
        await running.promise;
      });
      const analysis = appProps.onAnalyze();
      await flushTaskpaneWork();

      await expect(appProps.onClearReviewMemory()).resolves.toBe(false);
      expect(runtime.getResultsPanelState().cards).toHaveLength(2);

      running.resolve();
      await analysis;
    });

    it("drops the closed-review status when a new analysis starts", async () => {
      const { runtime, appProps, closeReview } = await openWithCards();
      await closeReview(appProps.onClearReviewMemory);
      expect(runtime.getTaskpaneShellState().isReviewClosed).toBe(true);

      await appProps.onAnalyze();
      await flushTaskpaneWork(40);

      expect(runtime.getTaskpaneShellState().isReviewClosed).toBe(false);
    });

    it("closing the review clears the memory and the cards and shows the status", async () => {
      const { runtime, appProps, closeReview } = await openWithCards();

      await expect(closeReview(appProps.onClearReviewMemory)).resolves.toBe(true);

      expect(mocks.ledgerClear).toHaveBeenCalledOnce();
      expect(runtime.getResultsPanelState().cards).toEqual([]);
      expect(runtime.getTaskpaneShellState().isReviewClosed).toBe(true);
    });

    it("closing a review that cannot be cleared keeps the cards and reports the failure", async () => {
      mocks.ledgerClear.mockRejectedValue(new Error("no part"));
      const { runtime, appProps, closeReview } = await openWithCards();

      await expect(closeReview(appProps.onClearReviewMemory)).resolves.toBe(false);

      expect(runtime.getResultsPanelState().cards).toHaveLength(2);
      expect(runtime.getTaskpaneShellState().isReviewClosed).toBe(false);
      expect(runtime.getTaskpaneShellState().status.type).toBe("error");
    });
  });
});
