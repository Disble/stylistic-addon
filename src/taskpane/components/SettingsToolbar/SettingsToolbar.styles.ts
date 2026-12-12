import { makeStyles, tokens } from "@fluentui/react-components";

/** Creates Griffel classes for the bottom settings toolbar. */
export const useSettingsToolbarStyles = makeStyles({
  root: {
    display: "flex",
    justifyContent: "space-between",
    columnGap: tokens.spacingHorizontalS,
    alignItems: "center",
    paddingTop: tokens.spacingVerticalS,
    paddingBottom: tokens.spacingVerticalS,
    paddingLeft: tokens.spacingHorizontalS,
    paddingRight: tokens.spacingHorizontalS,
    borderTopWidth: "1px",
    borderTopStyle: "solid",
    borderTopColor: tokens.colorNeutralStroke2,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  finished: {
    display: "flex",
    alignItems: "center",
    minWidth: 0,
    columnGap: tokens.spacingHorizontalS,
  },
  finishedLabel: {
    color: tokens.colorNeutralForeground2,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  button: {
    marginLeft: "auto",
    minWidth: "auto",
  },
});
