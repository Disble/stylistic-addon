import { makeStyles, tokens } from "@fluentui/react-components";
import { TWINKLE_KEYFRAMES, WHEN_REDUCED_MOTION } from "../../AnalysisWaitingMotion";

/** Creates Griffel classes for the section pills. */
export const useAnalysisSectionPillsStyles = makeStyles({
  root: {
    display: "flex",
    columnGap: "6px",
    flexShrink: 0,
  },
  pill: {
    display: "flex",
    alignItems: "center",
    columnGap: "5px",
    paddingTop: "3px",
    paddingBottom: "3px",
    paddingLeft: "9px",
    paddingRight: "9px",
    borderRadius: "12px",
    backgroundColor: "transparent",
    color: "#707070",
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    fontWeight: tokens.fontWeightRegular,
    transitionProperty: "background-color",
    transitionDuration: "400ms",
    ...WHEN_REDUCED_MOTION,
  },
  pillActive: {
    backgroundColor: tokens.colorBrandBackground2,
    color: tokens.colorBrandForeground2,
    fontWeight: tokens.fontWeightSemibold,
  },
  pillDone: {
    color: tokens.colorNeutralForeground2,
  },
  dot: {
    width: "6px",
    height: "6px",
    borderRadius: "3px",
    backgroundColor: "#C7C7C7",
  },
  dotDone: {
    backgroundColor: tokens.colorBrandBackground,
  },
  dotActive: {
    backgroundColor: tokens.colorBrandBackground,
    animationName: TWINKLE_KEYFRAMES,
    animationDuration: "1600ms",
    animationTimingFunction: "ease-in-out",
    animationIterationCount: "infinite",
    ...WHEN_REDUCED_MOTION,
  },
  srOnly: {
    position: "absolute",
    width: "1px",
    height: "1px",
    overflow: "hidden",
    clipPath: "inset(50%)",
    whiteSpace: "nowrap",
  },
});
