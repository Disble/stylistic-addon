import { makeStyles, tokens } from "@fluentui/react-components";

/** Creates Griffel classes for the results panel list and empty state. */
export const useResultsPanelStyles = makeStyles({
  root: {
    flex: "1 1 auto",
    minHeight: 0,
    overflowY: "auto",
    paddingBottom: tokens.spacingVerticalS,
  },
  list: {
    listStyle: "none",
    margin: 0,
    paddingTop: tokens.spacingVerticalS,
    paddingRight: 0,
    paddingBottom: 0,
    paddingLeft: 0,
  },
  sectionHeader: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    minHeight: "28px",
    paddingTop: tokens.spacingVerticalS,
  },
  sectionTitle: {
    display: "flex",
    alignItems: "baseline",
    columnGap: tokens.spacingHorizontalXS,
    margin: 0,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground2,
  },
  sectionCount: {
    fontWeight: tokens.fontWeightRegular,
    color: tokens.colorNeutralForeground3,
  },
  wordSlow: {
    paddingTop: tokens.spacingVerticalXS,
    color: tokens.colorNeutralForeground2,
  },
  empty: {
    paddingTop: tokens.spacingVerticalL,
    paddingBottom: tokens.spacingVerticalL,
    textAlign: "center",
    color: tokens.colorNeutralForeground3,
  },
});
