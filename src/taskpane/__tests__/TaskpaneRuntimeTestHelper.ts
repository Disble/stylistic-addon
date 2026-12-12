import type * as React from "react";
import { isValidElement } from "react";
import { vi } from "vitest";
import type { AppProps } from "../components/App";
import { getTaskpaneReactMocks, importTaskpane } from "./TaskpaneTestHelper";

/** Storage key of the apply-failure reporting choice in OfficeRuntime.storage. */
export const APPLY_FAILURE_REPORTING_KEY = "stylistic.preferences.apply-failure-reporting.v1";
/** Storage key under which the Word-comments preference is persisted. */
export const WORD_COMMENTS_KEY = "stylistic.preferences.word-comments.v1";

/** Returns the props of the App element the entrypoint rendered last. */
export function getRenderedAppProps(
  reactMocks: ReturnType<typeof getTaskpaneReactMocks>
): AppProps {
  const lastRenderCall = reactMocks.render.mock.calls[reactMocks.render.mock.calls.length - 1];
  const renderedTree = lastRenderCall?.[0];

  if (!isValidElement<{ children?: React.ReactNode }>(renderedTree)) {
    throw new Error("Missing rendered App element in React mock tree");
  }

  const appElement = renderedTree.props.children;
  if (!isValidElement<AppProps>(appElement)) {
    throw new Error("Missing rendered App element in React mock tree");
  }

  return appElement.props;
}

/** Imports the taskpane entrypoint plus the stores it drives. */
export async function importTaskpaneRuntime() {
  await importTaskpane();

  const [resultsPanelStore, taskpaneShellStore] = await Promise.all([
    import("../ResultsPanelStore"),
    import("../TaskpaneShellStore"),
  ]);

  return {
    acceptResultsPanelSuggestion: resultsPanelStore.acceptResultsPanelSuggestion,
    discardResultsPanelFailures: resultsPanelStore.discardResultsPanelFailures,
    discardResultsPanelSuggestion: resultsPanelStore.discardResultsPanelSuggestion,
    getResultsPanelState: resultsPanelStore.getResultsPanelState,
    resetResultsPanelState: resultsPanelStore.resetResultsPanelState,
    getTaskpaneShellState: taskpaneShellStore.getTaskpaneShellState,
    resetTaskpaneShellState: taskpaneShellStore.resetTaskpaneShellState,
    setTaskpaneSelectedGenero: taskpaneShellStore.setTaskpaneSelectedGenero,
  };
}

/** Minimal OfficeRuntime.storage double. */
type OfficeRuntimeStorageMock = {
  getItem: ReturnType<typeof vi.fn>;
  setItem: ReturnType<typeof vi.fn>;
  removeItem: ReturnType<typeof vi.fn>;
};

/** Installs OfficeRuntime.storage, returning the double in use. */
export function installOfficeRuntime(storage?: OfficeRuntimeStorageMock): OfficeRuntimeStorageMock {
  const resolvedStorage =
    storage ??
    ({
      getItem: vi.fn().mockResolvedValue(null),
      setItem: vi.fn().mockResolvedValue(undefined),
      removeItem: vi.fn().mockResolvedValue(undefined),
    } satisfies OfficeRuntimeStorageMock);

  (
    globalThis as unknown as { OfficeRuntime?: { storage?: OfficeRuntimeStorageMock } }
  ).OfficeRuntime = { storage: resolvedStorage };

  return resolvedStorage;
}

/** Lets queued promise chains of the entrypoint settle. */
export async function flushTaskpaneWork(times = 8) {
  await Array.from({ length: times }).reduce<Promise<void>>(
    (pending) => pending.then(() => undefined),
    Promise.resolve()
  );
}
