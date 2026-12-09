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
});
