import type * as React from "react";
import type { ClassSlots } from "../../ClassSlots";

/** Griffel class slots consumed by one action button section. */
export type ActionButtonSectionClasses = ClassSlots<"root" | "button">;

/** Props required to render one full-width call-to-action button with an inline spinner. */
export type ActionButtonSectionProps = Readonly<{
  appearance: "primary" | "secondary";
  /** Accessible name and idle text of the button. */
  label: string;
  /** Text shown while the action runs. */
  loadingLabel: string;
  /** Icon shown while idle; replaced by a spinner while loading. */
  icon: React.ReactElement;
  buttonTestId: string;
  spinnerTestId: string;
  classes: ActionButtonSectionClasses;
  isLoading: boolean;
  /** Hides the whole section when false; shown by default. */
  isVisible?: boolean;
  onAction: () => Promise<void> | void;
}>;
