import { makeStyles, tokens } from "@fluentui/react-components";
import {
  ENTER_EASING,
  ENTER_KEYFRAMES,
  FOLD_KEYFRAMES,
  WHEN_REDUCED_MOTION,
} from "../../AnalysisWaitingMotion";

/** Creates Griffel classes for the green summary strip and its fold. */
export const useResultsSummaryStripStyles = makeStyles({
  root: {
    display: "flex",
    alignItems: "flex-start",
    columnGap: tokens.spacingHorizontalM,
    flexShrink: 0,
    overflow: "hidden",
    paddingTop: tokens.spacingVerticalM,
    paddingBottom: tokens.spacingVerticalM,
    paddingLeft: tokens.spacingHorizontalM,
    paddingRight: tokens.spacingHorizontalM,
    marginBottom: tokens.spacingVerticalS,
    borderRadius: tokens.borderRadiusLarge,
    backgroundColor: tokens.colorStatusSuccessBackground1,
    animationName: ENTER_KEYFRAMES,
    animationDuration: "400ms",
    animationTimingFunction: ENTER_EASING,
    animationFillMode: "both",
    ...WHEN_REDUCED_MOTION,
  },
  folding: {
    animationName: FOLD_KEYFRAMES,
    animationDuration: "500ms",
    animationTimingFunction: ENTER_EASING,
    animationFillMode: "both",
    ...WHEN_REDUCED_MOTION,
  },
  icon: {
    flexShrink: 0,
    color: tokens.colorStatusSuccessForeground1,
  },
  text: {
    display: "flex",
    flexDirection: "column",
    rowGap: "2px",
    minWidth: 0,
  },
  title: {
    fontSize: tokens.fontSizeBase300,
    lineHeight: tokens.lineHeightBase300,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  note: {
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground2,
  },
});
