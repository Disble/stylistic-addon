import type { ClassSlots } from "../../ClassSlots";

/** Griffel class slots consumed by one settings switch section. */
export type SwitchSectionClasses = ClassSlots<"root">;

/** Copy and test hook that tell one settings switch apart from the others. */
export type SwitchSectionContent = Readonly<{
  /** Visible label of the switch. */
  label: string;
  /** Hint shown under the switch. */
  hint: string;
  /** `data-testid` of the switch. */
  testId: string;
}>;

/** Props required to render one settings switch bound to a draft value. */
export type SwitchSectionProps = Readonly<
  SwitchSectionContent & {
    checked: boolean;
    isDisabled: boolean;
    onChange: (checked: boolean) => void;
  }
>;
