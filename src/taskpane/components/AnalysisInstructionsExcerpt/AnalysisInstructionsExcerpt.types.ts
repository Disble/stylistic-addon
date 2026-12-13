import type { ClassSlots } from "../../ClassSlots";

/** Props of the excerpt of the user's saved correction instructions. */
export type AnalysisInstructionsExcerptProps = Readonly<{
  /** The instructions, already trimmed and never empty. */
  text: string;
}>;

/** Griffel class slots of the instructions excerpt. */
export type AnalysisInstructionsExcerptClasses = ClassSlots<"root" | "caption" | "quote">;
