import { makeStyles, tokens } from "@fluentui/react-components";
import { TWINKLE_KEYFRAMES, WHEN_REDUCED_MOTION } from "../../AnalysisWaitingMotion";

/** Creates Griffel classes for the section pills. */
export const useAnalysisSectionPillsStyles = makeStyles({
  root: {
    display: "flex",
    columnGap: tokens.spacingHorizontalXS,
    flexShrink: 0,
  },
  pill: {
    display: "flex",
    alignItems: "center",
    columnGap: tokens.spacingHorizontalXS,
    paddingTop: "3px",
    paddingBottom: "3px",
    paddingLeft: tokens.spacingHorizontalS,
    paddingRight: tokens.spacingHorizontalS,
    borderRadius: tokens.borderRadiusXLarge,
    backgroundColor: "transparent",
    color: tokens.colorNeutralForeground3,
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
    backgroundColor: tokens.colorNeutralStrokeAccessible,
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
