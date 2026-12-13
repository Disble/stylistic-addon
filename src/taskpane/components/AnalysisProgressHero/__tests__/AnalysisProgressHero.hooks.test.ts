import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { flushPromises, renderHook } from "../../../__tests__/HookRuntimeTestHelper";

vi.mock("../AnalysisProgressHero.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisProgressHeroStyles: () => styleSlots() };
});

import { beginAnalysisWaiting, recordAnalysisView } from "../../../AnalysisWaitingState";
import { useAnalysisProgressHero } from "../AnalysisProgressHero.hooks";
import type { AnalysisProgressHeroModelInput } from "../AnalysisProgressHero.types";

/** Builds the hook input, with spies for loading and cancelling. */
function makeInput(overrides: Partial<AnalysisProgressHeroModelInput> = {}) {
  const loadPreferences = vi.fn().mockResolvedValue({
    correctionInstructions: "  Respeta los\nregionalismos. ",
    correctionInstructionsMaxLength: 500,
  });
  const onCancelAnalysis = vi.fn();
  const input: AnalysisProgressHeroModelInput = {
    waiting: beginAnalysisWaiting(Date.now()),
    canCancel: true,
    loadPreferences,
    onCancelAnalysis,
    ...overrides,
  };
  return { input, loadPreferences, onCancelAnalysis };
}

describe("useAnalysisProgressHero", () => {
  beforeEach(() => {
    vi.useFakeTimers({ toFake: ["setInterval", "clearInterval", "Date"] });
    vi.setSystemTime(100_000);
  });

  afterEach(() => {
    vi.useRealTimers();
  });

  it("derives the waiting view from the state and the clock", () => {
    const { input } = makeInput();
    const { result } = renderHook(() => useAnalysisProgressHero(input));

    expect(result.current.view.headline).toBe("Preparando tu texto");
    expect(result.current.view.elapsed).toBe("0:00");
  });

  it("moves its clock along while mounted, and stops it on unmount", () => {
    const { input } = makeInput();
    const { result, unmount } = renderHook(() => useAnalysisProgressHero(input));

    vi.advanceTimersByTime(6_000);
    expect(result.current.view.elapsed).toBe("0:06");

    unmount();
    expect(vi.getTimerCount()).toBe(0);
  });

  it("loads the instructions only once the instructions pass shows", () => {
    const idle = makeInput();
    renderHook(() => useAnalysisProgressHero(idle.input));
    expect(idle.loadPreferences).not.toHaveBeenCalled();

    const waiting = recordAnalysisView(
      beginAnalysisWaiting(Date.now()),
      { progress: { pass: "instructions", section: "reading" }, profile: "unchanged" },
      Date.now()
    );
    const running = makeInput({ waiting });
    renderHook(() => useAnalysisProgressHero(running.input));
    expect(running.loadPreferences).toHaveBeenCalledTimes(1);
  });

  it("hands over the excerpt of the saved instructions once loaded", async () => {
    const waiting = recordAnalysisView(
      beginAnalysisWaiting(Date.now()),
      { progress: { pass: "instructions", section: "reading" }, profile: "unchanged" },
      Date.now()
    );
    const { input } = makeInput({ waiting });
    const { result } = renderHook(() => useAnalysisProgressHero(input));
    expect(result.current.instructions).toBeNull();

    await flushPromises();

    expect(result.current.instructions).toBe("Respeta los regionalismos.");
  });

  it("hides the excerpt when the user has none or the hub fails", async () => {
    const waiting = recordAnalysisView(
      beginAnalysisWaiting(Date.now()),
      { progress: { pass: "instructions", section: "reading" }, profile: "unchanged" },
      Date.now()
    );
    const none = makeInput({
      waiting,
      loadPreferences: vi
        .fn()
        .mockResolvedValue({ correctionInstructions: null, correctionInstructionsMaxLength: 500 }),
    });
    const failing = makeInput({
      waiting,
      loadPreferences: vi.fn().mockRejectedValue(new Error("x")),
    });
    const first = renderHook(() => useAnalysisProgressHero(none.input));
    const second = renderHook(() => useAnalysisProgressHero(failing.input));

    await flushPromises();

    expect(first.result.current.instructions).toBeNull();
    expect(second.result.current.instructions).toBeNull();
  });

  it("asks before cancelling, and keeps waiting when the user changes their mind", () => {
    const { input, onCancelAnalysis } = makeInput();
    const { result } = renderHook(() => useAnalysisProgressHero(input));
    expect(result.current.cancel.isConfirming).toBe(false);

    result.current.cancel.ask();
    expect(result.current.cancel.isConfirming).toBe(true);
    expect(onCancelAnalysis).not.toHaveBeenCalled();

    result.current.cancel.keepWaiting();
    expect(result.current.cancel.isConfirming).toBe(false);
    expect(onCancelAnalysis).not.toHaveBeenCalled();
  });

  it("cancels the analysis only once the user confirms", () => {
    const { input, onCancelAnalysis } = makeInput();
    const { result } = renderHook(() => useAnalysisProgressHero(input));

    result.current.cancel.ask();
    result.current.cancel.confirm();

    expect(onCancelAnalysis).toHaveBeenCalledTimes(1);
    expect(result.current.cancel.isConfirming).toBe(false);
  });

  it("drops the confirmation once the analysis can no longer be cancelled", () => {
    let canCancel = true;
    const { input } = makeInput();
    const { result } = renderHook(() => useAnalysisProgressHero({ ...input, canCancel }));

    result.current.cancel.ask();
    expect(result.current.cancel.isConfirming).toBe(true);

    canCancel = false;
    vi.advanceTimersByTime(1_000);

    expect(result.current.cancel.isConfirming).toBe(false);
  });
});
