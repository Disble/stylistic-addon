import { create } from "zustand";
import type { TaskpaneViewState } from "./TaskpaneViewStore.types";

/** Initial top-level taskpane view shown on first render. */
export const INITIAL_TASKPANE_VIEW_STATE: TaskpaneViewState = {
  view: "main",
};

/** Zustand store for the active top-level taskpane view. */
export const useTaskpaneViewStore = create<TaskpaneViewState>()(() => INITIAL_TASKPANE_VIEW_STATE);
