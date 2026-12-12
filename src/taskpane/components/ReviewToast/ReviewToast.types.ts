import type { ClassSlots } from "../../ClassSlots";

/** Props required to render one floating notice. */
export type ReviewToastProps = Readonly<{
  message: string;
  /** Label of the button the author can answer the notice with; no button without it. */
  actionLabel?: string;
  onAction?: () => void;
}>;

/** Griffel class slots consumed by the toast. */
export type ReviewToastClasses = ClassSlots<"root" | "message" | "action">;
