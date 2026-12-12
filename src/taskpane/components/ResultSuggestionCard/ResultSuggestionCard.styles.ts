import { makeStyles, tokens } from "@fluentui/react-components";

import { toBorderColors } from "./ResultSuggestionCard.helpers";

/** Creates Griffel classes for suggestion-card status, category, and diff visuals. */
export const useResultSuggestionCardStyles = makeStyles({
  root: {
    listStyle: "none",
    margin: 0,
    marginBottom: tokens.spacingVerticalM,
    padding: 0,
  },
  card: {
    position: "relative",
    paddingLeft: tokens.spacingHorizontalL,
    paddingRight: tokens.spacingHorizontalM,
    paddingTop: tokens.spacingVerticalM,
    paddingBottom: tokens.spacingVerticalM,
    rowGap: tokens.spacingVerticalS,
    overflow: "hidden",
    transitionProperty: "background-color, opacity, border-color",
    transitionDuration: tokens.durationNormal,
    transitionTimingFunction: tokens.curveEasyEase,
  },
  cardStatePending: {},
  cardStateAccepted: {
    backgroundColor: tokens.colorPaletteGreenBackground2,
    opacity: 0.78,
  },
  cardStateRejected: {
    backgroundColor: tokens.colorNeutralBackground3,
    opacity: 0.7,
  },
  cardStateFailed: {
    backgroundColor: tokens.colorPaletteRedBackground2,
    ...toBorderColors(tokens.colorPaletteRedBorder1),
  },
  cardStateNotFound: {
    backgroundColor: tokens.colorPaletteDarkOrangeBackground2,
    ...toBorderColors(tokens.colorPaletteDarkOrangeBorder1),
  },
  stripeBase: {
    position: "absolute",
    top: 0,
    bottom: 0,
    left: 0,
    width: "4px",
  },
  stripePending: {
    backgroundColor: tokens.colorBrandStroke1,
  },
  stripeAccepted: {
    backgroundColor: tokens.colorPaletteGreenBorder2,
  },
  stripeRejected: {
    backgroundColor: tokens.colorNeutralStroke1,
  },
  stripeFailed: {
    backgroundColor: tokens.colorPaletteRedBorder2,
  },
  stripeNotFound: {
    backgroundColor: tokens.colorPaletteDarkOrangeBorder2,
  },
  badgeRow: {
    display: "flex",
    flexWrap: "wrap",
    columnGap: tokens.spacingHorizontalS,
    rowGap: tokens.spacingVerticalXS,
    alignItems: "center",
  },
  categoryPillBase: {
    display: "inline-flex",
    alignItems: "center",
    height: "20px",
    paddingLeft: tokens.spacingHorizontalSNudge,
    paddingRight: tokens.spacingHorizontalSNudge,
    borderTopLeftRadius: tokens.borderRadiusCircular,
    borderTopRightRadius: tokens.borderRadiusCircular,
    borderBottomLeftRadius: tokens.borderRadiusCircular,
    borderBottomRightRadius: tokens.borderRadiusCircular,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    lineHeight: tokens.lineHeightBase200,
    letterSpacing: "0.01em",
    borderTopWidth: "1px",
    borderRightWidth: "1px",
    borderBottomWidth: "1px",
    borderLeftWidth: "1px",
    borderTopStyle: "solid",
    borderRightStyle: "solid",
    borderBottomStyle: "solid",
    borderLeftStyle: "solid",
  },
  categoryGrammar: {
    color: tokens.colorPaletteCornflowerForeground2,
    backgroundColor: tokens.colorPaletteCornflowerBackground2,
    ...toBorderColors(tokens.colorPaletteCornflowerBorderActive),
  },
  categorySpelling: {
    color: tokens.colorPaletteLavenderForeground2,
    backgroundColor: tokens.colorPaletteLavenderBackground2,
    ...toBorderColors(tokens.colorPaletteLavenderBorderActive),
  },
  categoryPunctuation: {
    color: tokens.colorPaletteLightTealForeground2,
    backgroundColor: tokens.colorPaletteLightTealBackground2,
    ...toBorderColors(tokens.colorPaletteLightTealBorderActive),
  },
  categoryStyle: {
    color: tokens.colorPalettePeachForeground2,
    backgroundColor: tokens.colorPalettePeachBackground2,
    ...toBorderColors(tokens.colorPalettePeachBorderActive),
  },
  categoryNeutral: {
    color: tokens.colorPaletteMinkForeground2,
    backgroundColor: tokens.colorPaletteMinkBackground2,
    ...toBorderColors(tokens.colorPaletteMinkBorderActive),
  },
  severityIndicator: {
    display: "inline-flex",
    alignItems: "center",
    columnGap: tokens.spacingHorizontalXXS,
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
  },
  severityDotBase: {
    width: "6px",
    height: "6px",
    borderTopLeftRadius: "50%",
    borderTopRightRadius: "50%",
    borderBottomLeftRadius: "50%",
    borderBottomRightRadius: "50%",
    flexShrink: 0,
  },
  severityDotHigh: {
    backgroundColor: tokens.colorPaletteRedBackground3,
  },
  severityDotMedium: {
    backgroundColor: tokens.colorPaletteMarigoldBackground3,
  },
  severityDotLow: {
    backgroundColor: tokens.colorNeutralStroke1,
  },
  severityLabel: {
    fontWeight: tokens.fontWeightMedium,
    position: "relative",
    bottom: "2px",
    textTransform: "lowercase",
  },
  statusIconBase: {
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    marginLeft: "auto",
    fontSize: "18px",
    lineHeight: 1,
  },
  statusIconAccepted: {
    color: tokens.colorPaletteGreenForeground1,
  },
  statusIconRejected: {
    color: tokens.colorNeutralForeground3,
  },
  statusIconFailed: {
    color: tokens.colorPaletteRedForeground1,
  },
  statusIconNotFound: {
    color: tokens.colorPaletteDarkOrangeForeground1,
  },
  diff: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalXXS,
    paddingTop: tokens.spacingVerticalXS,
  },
  original: {
    color: tokens.colorPaletteRedForeground1,
    overflowWrap: "anywhere",
  },
  suggested: {
    color: tokens.colorPaletteGreenForeground1,
    overflowWrap: "anywhere",
  },
  justification: {
    color: tokens.colorNeutralForeground2,
    overflowWrap: "anywhere",
    margin: 0,
  },
  clickableArea: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalXS,
    background: "transparent",
    border: "none",
    padding: 0,
    margin: 0,
    textAlign: "left",
    cursor: "pointer",
    color: "inherit",
    width: "100%",
  },
  failureLabel: {
    color: tokens.colorPaletteRedForeground1,
    fontWeight: tokens.fontWeightSemibold,
  },
  failureDetail: {
    color: tokens.colorNeutralForeground3,
  },
  note: {
    color: tokens.colorNeutralForeground3,
    fontStyle: "italic",
  },
  footer: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalS,
    paddingTop: tokens.spacingVerticalXS,
  },
  actions: {
    display: "flex",
    columnGap: tokens.spacingHorizontalXS,
    alignItems: "center",
  },
  feedbackTextarea: {
    width: "100%",
  },
});
