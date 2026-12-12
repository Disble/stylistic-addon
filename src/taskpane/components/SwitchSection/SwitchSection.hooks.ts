import { useSwitchSectionStyles } from "./SwitchSection.styles";
import type { SwitchSectionClasses } from "./SwitchSection.types";

/** Returns Griffel classes for a settings switch section. */
export function useSwitchSection(): SwitchSectionClasses {
  return useSwitchSectionStyles();
}
