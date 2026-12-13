import { makeStyles, tokens } from "@fluentui/react-components";
import { ENTER_EASING, ENTER_KEYFRAMES, WHEN_REDUCED_MOTION } from "../../AnalysisWaitingMotion";

/** Creates Griffel classes for the waiting screen's own layout; its pieces style themselves. */
export const useAnalysisProgressHeroStyles = makeStyles({
  // The pane already pads 20px above and 16px at the sides; this tops it up to 20/20/14.
  root: {
    flex: "1 1 auto",
    display: "flex",
    flexDirection: "column",
    minHeight: 0,
    boxSizing: "border-box",
    rowGap: "12px",
    paddingTop: 0,
    paddingRight: "4px",
    paddingBottom: "14px",
    paddingLeft: "4px",
    animationName: ENTER_KEYFRAMES,
    animationDuration: "400ms",
    animationTimingFunction: ENTER_EASING,
    animationFillMode: "both",
    ...WHEN_REDUCED_MOTION,
  },
  header: {
    display: "flex",
    alignItems: "flex-start",
    justifyContent: "space-between",
    columnGap: "12px",
    flexShrink: 0,
  },
  titleBlock: {
    minWidth: 0,
  },
  title: {
    margin: 0,
    fontSize: tokens.fontSizeBase400,
    lineHeight: tokens.lineHeightBase400,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  documentName: {
    margin: "2px 0 0",
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground3,
    whiteSpace: "nowrap",
    overflow: "hidden",
    textOverflow: "ellipsis",
  },
  elapsed: {
    fontSize: "13px",
    lineHeight: "22px",
    fontVariantNumeric: "tabular-nums",
    color: tokens.colorNeutralForeground2,
  },
  srOnly: {
    position: "absolute",
    width: "1px",
    height: "1px",
    overflow: "hidden",
    clipPath: "inset(50%)",
    whiteSpace: "nowrap",
  },
  now: {
    display: "flex",
    flexDirection: "column",
    rowGap: "2px",
    flexShrink: 0,
  },
  headline: {
    fontSize: "15px",
    lineHeight: "22px",
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
  detail: {
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground3,
    fontVariantNumeric: "tabular-nums",
  },
  spacer: {
    flexGrow: 1,
  },
  actions: {
    flexShrink: 0,
    display: "flex",
    flexDirection: "column",
    alignItems: "stretch",
    rowGap: tokens.spacingVerticalS,
  },
  primaryButton: {
    boxSizing: "border-box",
  },
  hint: {
    margin: 0,
    textAlign: "center",
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    color: tokens.colorNeutralForeground3,
  },
});
