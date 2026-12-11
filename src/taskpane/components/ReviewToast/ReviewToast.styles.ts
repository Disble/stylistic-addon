import { makeStyles, tokens } from "@fluentui/react-components";

/** Creates Griffel classes for the floating toast: an overlay that takes no layout space. */
export const useReviewToastStyles = makeStyles({
  root: {
    position: "fixed",
    left: tokens.spacingHorizontalM,
    right: tokens.spacingHorizontalM,
    // Clears the bottom settings bar so the toast floats over the list, not over the gear.
    bottom: "64px",
    zIndex: 10,
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    columnGap: tokens.spacingHorizontalS,
    paddingTop: tokens.spacingVerticalS,
    paddingBottom: tokens.spacingVerticalS,
    paddingLeft: tokens.spacingHorizontalM,
    paddingRight: tokens.spacingHorizontalS,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground1,
    boxShadow: tokens.shadow16,
    pointerEvents: "auto",
  },
  message: {
    minWidth: 0,
    color: tokens.colorNeutralForeground1,
  },
  action: {
    flexShrink: 0,
  },
});
