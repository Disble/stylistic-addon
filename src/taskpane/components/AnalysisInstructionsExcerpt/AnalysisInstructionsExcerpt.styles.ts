import { makeStyles, tokens } from "@fluentui/react-components";
import { ENTER_EASING, ENTER_KEYFRAMES, WHEN_REDUCED_MOTION } from "../../AnalysisWaitingMotion";

/** Creates Griffel classes for the instructions excerpt, clamped to two lines. */
export const useAnalysisInstructionsExcerptStyles = makeStyles({
  root: {
    margin: 0,
    flexShrink: 0,
    paddingTop: tokens.spacingVerticalS,
    paddingBottom: tokens.spacingVerticalS,
    paddingLeft: tokens.spacingHorizontalM,
    paddingRight: tokens.spacingHorizontalM,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground2,
    animationName: ENTER_KEYFRAMES,
    animationDuration: "400ms",
    animationTimingFunction: ENTER_EASING,
    animationFillMode: "both",
    ...WHEN_REDUCED_MOTION,
  },
  caption: {
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground3,
  },
  quote: {
    marginTop: "2px",
    marginBottom: 0,
    marginLeft: 0,
    marginRight: 0,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase300,
    color: tokens.colorNeutralForeground1,
    display: "-webkit-box",
    WebkitLineClamp: 2,
    WebkitBoxOrient: "vertical",
    overflow: "hidden",
  },
});
