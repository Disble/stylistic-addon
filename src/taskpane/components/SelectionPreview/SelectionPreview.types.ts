import type { ClassSlots } from "../../ClassSlots";

/** Griffel class slots consumed by the selection preview banner. */
type SelectionPreviewClasses = ClassSlots<"root" | "icon" | "label">;

/** Props required to render the current Word selection preview. */
export type SelectionPreviewProps = Readonly<{
  isVisible: boolean;
  charCount: number;
  preview: string;
  classes: SelectionPreviewClasses;
}>;
