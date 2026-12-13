import type { MarkingCardView } from "../../AnalysisWaitingView";
import type { ClassSlots } from "../../ClassSlots";

/** Props of the card showing the suggestion Word is marking. */
export type AnalysisMarkingCardProps = Readonly<{
  card: MarkingCardView;
  /** The "En tu documento: …" line of the suggestions already marked. */
  tally: string;
}>;

/** Griffel class slots of the marking card. */
export type AnalysisMarkingCardClasses = ClassSlots<
  | "root"
  | "card"
  | "header"
  | "category"
  | "kind"
  | "spinner"
  | "text"
  | "deleted"
  | "inserted"
  | "highlighted"
  | "why"
  | "tally"
>;
