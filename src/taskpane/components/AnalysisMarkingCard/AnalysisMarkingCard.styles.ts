import { makeStyles, tokens } from "@fluentui/react-components";
import { ENTER_EASING, ENTER_KEYFRAMES, WHEN_REDUCED_MOTION } from "../../AnalysisWaitingMotion";

/** Creates Griffel classes for the marking card and the tally under it. */
export const useAnalysisMarkingCardStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalS,
    flexShrink: 0,
  },
  card: {
    display: "flex",
    flexDirection: "column",
    rowGap: "6px",
    paddingTop: tokens.spacingVerticalM,
    paddingBottom: tokens.spacingVerticalM,
    paddingLeft: tokens.spacingHorizontalM,
    paddingRight: tokens.spacingHorizontalM,
    borderRadius: tokens.borderRadiusLarge,
    backgroundColor: tokens.colorNeutralBackground1,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    boxShadow: tokens.shadow4,
    animationName: ENTER_KEYFRAMES,
    animationDuration: "400ms",
    animationTimingFunction: ENTER_EASING,
    animationFillMode: "both",
    ...WHEN_REDUCED_MOTION,
  },
  header: {
    display: "flex",
    alignItems: "center",
    columnGap: tokens.spacingHorizontalS,
  },
  category: {
    paddingTop: "2px",
    paddingBottom: "2px",
    paddingLeft: tokens.spacingHorizontalS,
    paddingRight: tokens.spacingHorizontalS,
    borderRadius: tokens.borderRadiusLarge,
    backgroundColor: tokens.colorPaletteMarigoldBackground2,
    color: tokens.colorPaletteMarigoldForeground2,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  kind: {
    flexGrow: 1,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground3,
  },
  spinner: {
    flexShrink: 0,
  },
  text: {
    margin: 0,
    fontSize: tokens.fontSizeBase300,
    lineHeight: tokens.lineHeightBase300,
    color: tokens.colorNeutralForeground1,
    overflowWrap: "anywhere",
  },
  deleted: {
    color: tokens.colorNeutralForeground3,
  },
  inserted: {
    color: tokens.colorBrandForeground2,
    textDecorationColor: tokens.colorBrandForeground1,
  },
  highlighted: {
    backgroundColor: tokens.colorPaletteMarigoldBackground2,
    color: "inherit",
    paddingLeft: "2px",
    paddingRight: "2px",
  },
  why: {
    margin: 0,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground2,
  },
  tally: {
    margin: 0,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground3,
  },
});
