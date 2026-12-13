import type { JourneyNodeView } from "../../AnalysisWaitingView";
import type { ClassSlots } from "../../ClassSlots";

/** Props of the journey: the five nodes and how much of the track is filled. */
export type AnalysisJourneyProps = Readonly<{
  nodes: readonly JourneyNodeView[];
  /** How much of the track is filled, from 0 to 100. */
  trackPercent: number;
}>;

/** Griffel class slots of the journey. */
export type AnalysisJourneyClasses = ClassSlots<
  | "root"
  | "track"
  | "trackFill"
  | "node"
  | "circleWrap"
  | "circle"
  | "circleDone"
  | "circleActive"
  | "circlePending"
  | "ring"
  | "label"
  | "labelActive"
  | "srOnly"
>;
