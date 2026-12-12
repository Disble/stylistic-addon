import { useCorrectionInstructionsSectionStyles } from "./CorrectionInstructionsSection.styles";
import type {
  CorrectionInstructionsSectionClasses,
  CorrectionInstructionsSectionState,
} from "./CorrectionInstructionsSection.types";

/**
 * Aggregates the state needed to render the correction-instructions section:
 * pre-built classes, the live counter label, and an `isAtLimit` flag the
 * component uses to switch the counter color when the user is at the limit.
 */
export function useCorrectionInstructionsSection(
  value: string,
  maxLength: number
): CorrectionInstructionsSectionState {
  const styles = useCorrectionInstructionsSectionStyles();
  const classes: CorrectionInstructionsSectionClasses = {
    root: styles.root,
    header: styles.header,
    title: styles.title,
    description: styles.description,
    textarea: styles.textarea,
    footer: styles.footer,
    counter: styles.counter,
    counterLimit: styles.counterLimit,
  };
  const length = value.length;
  return {
    classes,
    isAtLimit: length >= maxLength,
    counterLabel: `${length} / ${maxLength}`,
  };
}
