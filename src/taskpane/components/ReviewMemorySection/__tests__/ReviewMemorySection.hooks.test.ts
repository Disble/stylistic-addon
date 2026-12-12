import { describe, expect, it, vi } from "vitest";
import { flushPromises, renderHook } from "../../../__tests__/HookRuntimeTestHelper";

vi.mock("../ReviewMemorySection.styles", () => ({
  useReviewMemorySectionStyles: () => ({
    root: "root",
    title: "title",
    description: "description",
    button: "button",
    confirmation: "confirmation",
    warning: "warning",
    actions: "actions",
    message: "message",
  }),
}));

import { REVIEW_MEMORY_INITIAL_STATE } from "../ReviewMemorySection.constants";
import { useReviewMemorySection } from "../ReviewMemorySection.hooks";

/** Mounts the hook with spy dependencies, the pending check answering as given. */
function mount(hasPending: boolean | Error = true, cleared: boolean | Error = true) {
  const onHasPending = vi
    .fn<() => Promise<boolean>>()
    .mockImplementation(() =>
      hasPending instanceof Error ? Promise.reject(hasPending) : Promise.resolve(hasPending)
    );
  const onClear = vi
    .fn<() => Promise<boolean>>()
    .mockImplementation(() =>
      cleared instanceof Error ? Promise.reject(cleared) : Promise.resolve(cleared)
    );
  const view = renderHook(() => useReviewMemorySection({ onHasPending, onClear }));
  return { view, onHasPending, onClear };
}

describe("useReviewMemorySection", () => {
  it("starts idle and exposes the style classes", () => {
    const { view } = mount();

    expect(view.result.current.state).toEqual(REVIEW_MEMORY_INITIAL_STATE);
    expect(view.result.current.classes.root).toBe("root");
    expect(view.result.current.classes.confirmation).toBe("confirmation");
  });

  it("checks the pending suggestions, then asks for confirmation with the answer", async () => {
    const { view, onHasPending } = mount(false);

    view.result.current.onRequestClear();
    expect(view.result.current.state.step).toBe("checking");
    await flushPromises();

    expect(onHasPending).toHaveBeenCalledTimes(1);
    expect(view.result.current.state).toMatchObject({ step: "confirming", hasPending: false });
  });

  it("warns as if suggestions were pending when the check fails", async () => {
    const { view } = mount(new Error("sin acceso"));

    view.result.current.onRequestClear();
    await flushPromises();

    expect(view.result.current.state).toMatchObject({ step: "confirming", hasPending: true });
  });

  it("goes back to idle when the author cancels the confirmation", async () => {
    const { view } = mount();
    view.result.current.onRequestClear();
    await flushPromises();

    view.result.current.onCancel();

    expect(view.result.current.state).toEqual(REVIEW_MEMORY_INITIAL_STATE);
  });

  it("clears the memory on confirm and reports success", async () => {
    const { view, onClear } = mount();
    view.result.current.onRequestClear();
    await flushPromises();

    view.result.current.onConfirm();
    expect(view.result.current.state.step).toBe("clearing");
    await flushPromises();

    expect(onClear).toHaveBeenCalledTimes(1);
    expect(view.result.current.state).toMatchObject({ step: "idle", outcome: "success" });
  });

  it("reports a failure when the clear is refused or throws", async () => {
    const refused = mount(true, false);
    refused.view.result.current.onConfirm();
    await flushPromises();
    expect(refused.view.result.current.state).toMatchObject({ step: "idle", outcome: "failure" });

    const thrown = mount(true, new Error("boom"));
    thrown.view.result.current.onConfirm();
    await flushPromises();
    expect(thrown.view.result.current.state).toMatchObject({ step: "idle", outcome: "failure" });
  });
});
