import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { SelectionSnapshot } from "../../../../domain/selection/SelectionSnapshot.types";
import { WordSelectionMonitorAdapter } from "../WordSelectionMonitorAdapter";

/** Handler signature Office invokes when the document selection changes. */
type SelectionChangedHandler = (event: { type: string }) => void;

/** Fake Office surface that records the registered selection handler. */
interface OfficeHarness {
  trigger: () => void;
  addHandlerAsync: ReturnType<typeof vi.fn>;
}

/** Installs a fake Office global and returns the handles the tests drive. */
function setupOfficeHarness(): OfficeHarness {
  let registeredHandler: SelectionChangedHandler | undefined;
  const addHandlerAsync = vi.fn(
    (
      _eventType: string,
      handler: SelectionChangedHandler,
      callback?: (asyncResult: { status: string }) => void
    ) => {
      registeredHandler = handler;
      callback?.({ status: "succeeded" });
    }
  );
  (globalThis as any).Office = {
    EventType: { DocumentSelectionChanged: "documentSelectionChanged" },
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    context: {
      document: {
        addHandlerAsync,
      },
    },
  };

  return {
    trigger: () => registeredHandler?.({ type: "documentSelectionChanged" }),
    addHandlerAsync,
  };
}

/**
 * Serves one queued selection text per `Word.run`. When `gated`, each read
 * waits until the test calls `releaseNext`, so reads can be held in flight.
 */
function setupWordRunMock(selectionTexts: string[], { gated = false } = {}) {
  const queue = [...selectionTexts];
  const gates: Array<() => void> = [];
  const wordRun = vi.fn(async (callback: (ctx: any) => Promise<unknown>) => {
    if (gated) {
      await new Promise<void>((resolve) => gates.push(resolve));
    }
    const text = queue.shift() ?? "";
    const selection = {
      text,
      load: vi.fn(),
    };
    const ctx = {
      document: { getSelection: () => selection },
      sync: vi.fn(async () => {}),
    };
    return callback(ctx);
  });
  (globalThis as any).Word = { run: wordRun };
  return {
    wordRun,
    releaseNext: () => gates.shift()?.(),
    heldReads: () => gates.length,
  };
}

describe("WordSelectionMonitorAdapter", () => {
  beforeEach(() => {
    vi.useFakeTimers();
  });

  afterEach(() => {
    vi.useRealTimers();
    delete (globalThis as any).Office;
    delete (globalThis as any).Word;
  });

  it("emits an initial empty snapshot when no selection is active", async () => {
    setupOfficeHarness();
    setupWordRunMock([""]);
    const monitor = new WordSelectionMonitorAdapter();
    const listener = vi.fn<(snapshot: SelectionSnapshot) => void>();

    monitor.subscribe(listener);
    await vi.runAllTimersAsync();

    expect(listener).toHaveBeenCalledWith({
      hasSelection: false,
      charCount: 0,
      preview: "",
    });
  });

  it("emits a snapshot with charCount and truncated preview when selection has text", async () => {
    const office = setupOfficeHarness();
    const longSelection = "A".repeat(150);
    setupWordRunMock(["", longSelection]);
    const monitor = new WordSelectionMonitorAdapter({ previewMaxChars: 80 });
    const listener = vi.fn<(snapshot: SelectionSnapshot) => void>();

    monitor.subscribe(listener);
    await vi.runAllTimersAsync();
    office.trigger();
    await vi.runAllTimersAsync();

    const lastCall = listener.mock.calls[listener.mock.calls.length - 1][0];
    expect(lastCall.hasSelection).toBe(true);
    expect(lastCall.charCount).toBe(150);
    expect(lastCall.preview).toBe(`${"A".repeat(80)}…`);
  });

  it("treats a whitespace-only selection as no selection", async () => {
    const office = setupOfficeHarness();
    setupWordRunMock(["", "   \n\t  "]);
    const monitor = new WordSelectionMonitorAdapter();
    const listener = vi.fn<(snapshot: SelectionSnapshot) => void>();

    monitor.subscribe(listener);
    await vi.runAllTimersAsync();
    office.trigger();
    await vi.runAllTimersAsync();

    const lastCall = listener.mock.calls[listener.mock.calls.length - 1][0];
    expect(lastCall.hasSelection).toBe(false);
    expect(lastCall.charCount).toBe(0);
    expect(lastCall.preview).toBe("");
  });

  it("registers the Office handler once and serves every subscriber the latest selection", async () => {
    const office = setupOfficeHarness();
    setupWordRunMock(["", "", "hola"]);
    const monitor = new WordSelectionMonitorAdapter();
    const listenerA = vi.fn<(snapshot: SelectionSnapshot) => void>();
    const listenerB = vi.fn<(snapshot: SelectionSnapshot) => void>();

    monitor.subscribe(listenerA);
    monitor.subscribe(listenerB);
    await vi.runAllTimersAsync();
    office.trigger();
    await vi.runAllTimersAsync();

    const hola = { hasSelection: true, charCount: 4, preview: "hola" };
    expect(office.addHandlerAsync).toHaveBeenCalledTimes(1);
    expect(listenerA).toHaveBeenLastCalledWith(hola);
    expect(listenerB).toHaveBeenLastCalledWith(hola);
  });

  it("reads the selection once more after a burst of changes, not once per change", async () => {
    const office = setupOfficeHarness();
    const { wordRun, releaseNext, heldReads } = setupWordRunMock(["", "primera", "final"], {
      gated: true,
    });
    const monitor = new WordSelectionMonitorAdapter();
    const listener = vi.fn<(snapshot: SelectionSnapshot) => void>();

    monitor.subscribe(listener);
    await vi.runAllTimersAsync();
    releaseNext();
    await vi.runAllTimersAsync();

    office.trigger();
    await vi.runAllTimersAsync();
    office.trigger();
    office.trigger();
    office.trigger();
    await vi.runAllTimersAsync();
    releaseNext();
    await vi.runAllTimersAsync();
    releaseNext();
    await vi.runAllTimersAsync();

    expect(wordRun).toHaveBeenCalledTimes(3);
    expect(heldReads()).toBe(0);
    expect(listener).toHaveBeenLastCalledWith({
      hasSelection: true,
      charCount: 5,
      preview: "final",
    });
  });

  it("stops notifying a listener after its unsubscribe is called", async () => {
    const office = setupOfficeHarness();
    setupWordRunMock(["", "actualizado"]);
    const monitor = new WordSelectionMonitorAdapter();
    const listener = vi.fn<(snapshot: SelectionSnapshot) => void>();

    const unsubscribe = monitor.subscribe(listener);
    await vi.runAllTimersAsync();
    unsubscribe();
    listener.mockClear();
    office.trigger();
    await vi.runAllTimersAsync();

    expect(listener).not.toHaveBeenCalled();
  });
});
