import type { ClassSlots } from "../../ClassSlots";

/** Props required to render the settings toolbar action. */
export type SettingsToolbarProps = Readonly<{
  isDisabled?: boolean;
  /** Whether nothing is left to review; the bar then offers to close the review. */
  isReviewFinished?: boolean;
  onCloseReview?: () => void;
  onOpenSettings: () => void;
}>;

/** Griffel class slots consumed by the settings toolbar. */
export type SettingsToolbarClasses = ClassSlots<"root" | "finished" | "finishedLabel" | "button">;
