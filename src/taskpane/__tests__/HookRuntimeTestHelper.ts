import { vi } from "vitest";

/** Mutable bookkeeping shared by the mocked React hooks and `renderHook`. */
const runtime = vi.hoisted(() => {
  /** One hook slot: its current value plus, for effects, the deps and cleanup. */
  type Slot = {
    value?: unknown;
    set?: (next: unknown) => void;
    deps?: readonly unknown[];
    cleanup?: (() => void) | undefined;
  };

  const state = {
    slots: [] as Slot[],
    index: 0,
    effects: [] as Array<() => void>,
    rerender: undefined as undefined | (() => void),
  };

  /** Tells whether a hook with the given deps has to run again. */
  const depsChanged = (previous?: readonly unknown[], next?: readonly unknown[]): boolean =>
    previous === undefined ||
    next === undefined ||
    previous.length !== next.length ||
    next.some((dep, position) => !Object.is(dep, previous[position]));

  /** Returns the slot of the hook being called, creating it on the first render. */
  const nextSlot = (): { slot: Slot; isNew: boolean } => {
    const position = state.index++;
    const isNew = state.slots[position] === undefined;
    if (isNew) {
      state.slots[position] = {};
    }
    return { slot: state.slots[position], isNew };
  };

  /** Mock of `React.useState` that re-renders the hook tree synchronously. */
  const useState = (initial: unknown) => {
    const { slot, isNew } = nextSlot();
    if (isNew) {
      slot.value = typeof initial === "function" ? (initial as () => unknown)() : initial;
      slot.set = (next) => {
        const resolved =
          typeof next === "function" ? (next as (current: unknown) => unknown)(slot.value) : next;
        if (!Object.is(resolved, slot.value)) {
          slot.value = resolved;
          state.rerender?.();
        }
      };
    }
    return [slot.value, slot.set];
  };

  /** Mock of `React.useReducer` with a stable dispatch. */
  const useReducer = (
    reducer: (current: unknown, action: unknown) => unknown,
    initial: unknown
  ) => {
    const { slot, isNew } = nextSlot();
    if (isNew) {
      slot.value = initial;
      slot.set = (action) => {
        slot.value = reducer(slot.value, action);
        state.rerender?.();
      };
    }
    return [slot.value, slot.set];
  };

  /** Mock of `React.useEffect` that runs after the render, once per deps change. */
  const useEffect = (effect: () => void | (() => void), deps?: readonly unknown[]) => {
    const { slot } = nextSlot();
    if (depsChanged(slot.deps, deps)) {
      slot.deps = deps;
      state.effects.push(() => {
        slot.cleanup?.();
        const cleanup = effect();
        slot.cleanup = typeof cleanup === "function" ? cleanup : undefined;
      });
    }
  };

  /** Mock of `React.useCallback` that keeps the function while its deps hold. */
  const useCallback = (callback: unknown, deps?: readonly unknown[]) => {
    const { slot } = nextSlot();
    if (depsChanged(slot.deps, deps)) {
      slot.deps = deps;
      slot.value = callback;
    }
    return slot.value;
  };

  /** Mock of `React.useMemo` that recomputes while its deps change. */
  const useMemo = (factory: () => unknown, deps?: readonly unknown[]) => {
    const { slot } = nextSlot();
    if (depsChanged(slot.deps, deps)) {
      slot.deps = deps;
      slot.value = factory();
    }
    return slot.value;
  };

  return { state, useState, useReducer, useEffect, useCallback, useMemo };
});

vi.mock("react", async (importOriginal) => {
  const actual = await importOriginal<typeof import("react")>();
  const hooks = {
    useState: runtime.useState,
    useReducer: runtime.useReducer,
    useEffect: runtime.useEffect,
    useCallback: runtime.useCallback,
    useMemo: runtime.useMemo,
  };
  return { ...actual, ...hooks, default: { ...actual, ...hooks } };
});

/** What `renderHook` hands back: the latest value of the callback and a way to unmount it. */
export type RenderedHook<T> = Readonly<{
  result: { current: T };
  unmount: () => void;
}>;

/**
 * Runs a callback that calls React hooks, re-running it after every state change
 * and running its effects after each render, like a minimal React root would.
 */
export function renderHook<T>(callback: () => T): RenderedHook<T> {
  const slots: (typeof runtime.state.slots)[number][] = [];
  const result = { current: undefined as T };
  let isRendering = false;
  let isDirty = false;

  const render = (): void => {
    if (isRendering) {
      isDirty = true;
      return;
    }
    isRendering = true;
    try {
      do {
        isDirty = false;
        runtime.state.slots = slots;
        runtime.state.index = 0;
        runtime.state.effects = [];
        runtime.state.rerender = render;
        result.current = callback();
        for (const runEffect of runtime.state.effects) {
          runEffect();
        }
      } while (isDirty);
    } finally {
      isRendering = false;
    }
  };

  render();

  return {
    result,
    unmount: () => {
      for (const slot of slots) {
        slot.cleanup?.();
      }
    },
  };
}

/** Lets pending promise continuations and the state updates they trigger settle. */
export function flushPromises(): Promise<void> {
  return new Promise((resolve) => {
    setTimeout(resolve, 0);
  });
}
