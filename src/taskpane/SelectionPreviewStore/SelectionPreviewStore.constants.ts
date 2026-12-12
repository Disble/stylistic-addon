import { create } from "zustand";
import type { SelectionSnapshot } from "../../domain/selection/SelectionSnapshot.types";

/** Initial empty selection snapshot used by the taskpane preview store. */
export const INITIAL_SELECTION_PREVIEW_STATE: SelectionSnapshot = {
  hasSelection: false,
  charCount: 0,
  preview: "",
};

/** Zustand store holding the latest selection snapshot reported by the host. */
export const useSelectionPreviewStore = create<SelectionSnapshot>()(
  () => INITIAL_SELECTION_PREVIEW_STATE
);
