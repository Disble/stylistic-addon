import type { ProfileStatus } from "../../../domain/analysis/Analysis.types";
import type { ClassSlots } from "../../ClassSlots";

/** Props of the green strip announcing the changes marked in the document. */
export type ResultsSummaryStripProps = Readonly<{
  /** How many suggestions the document marked. */
  markedCount: number;
  /** Status of the style-profile update, when the hub reported it. */
  profile: ProfileStatus | undefined;
  /** Whether the strip is folding away. */
  isFolding: boolean;
}>;

/** The two lines of the strip. */
export type ResultsStripCopy = Readonly<{
  title: string;
  note: string;
}>;

/** Griffel class slots of the summary strip. */
export type ResultsSummaryStripClasses = ClassSlots<
  "root" | "folding" | "icon" | "text" | "title" | "note"
>;
