import { makeStyles, tokens } from "@fluentui/react-components";

/** Griffel styles for the review-memory section. */
export const useReviewMemorySectionStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalS,
    marginBottom: tokens.spacingVerticalM,
  },
  title: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase300,
  },
  description: {
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
  },
  button: {
    alignSelf: "flex-start",
  },
  confirmation: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalXS,
  },
  warning: {
    color: tokens.colorPaletteDarkOrangeForeground1,
    fontSize: tokens.fontSizeBase200,
  },
  actions: {
    display: "flex",
    columnGap: tokens.spacingHorizontalS,
  },
  message: {
    fontSize: tokens.fontSizeBase200,
  },
});
