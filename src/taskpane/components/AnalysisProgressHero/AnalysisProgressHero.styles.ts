import { makeStyles, tokens } from "@fluentui/react-components";

import { wandWiggle, sparklePulseFast, linePulse } from "./AnalysisProgressHero.constants";

/** Creates Griffel classes for the hero-style analysis-progress surface and illustration. */
export const useAnalysisProgressHeroStyles = makeStyles({
  illustration: {
    width: "200px",
    maxWidth: "100%",
    height: "auto",
    flexShrink: 0,
  },
  illustrationDoc: {
    color: tokens.colorBrandForeground1,
  },
  illustrationWand: {
    transformOrigin: "190px 22px",
    transformBox: "fill-box",
    animationName: wandWiggle,
    animationDuration: "1800ms",
    animationIterationCount: "infinite",
    animationTimingFunction: "ease-in-out",
  },
  illustrationSparkle: {
    transformOrigin: "center",
    transformBox: "fill-box",
    animationName: sparklePulseFast,
    animationIterationCount: "infinite",
    animationTimingFunction: "ease-in-out",
  },
  illustrationSparkle1: {
    animationDuration: "1400ms",
  },
  illustrationSparkle2: {
    animationDuration: "1600ms",
    animationDelay: "300ms",
  },
  illustrationSparkle3: {
    animationDuration: "1200ms",
    animationDelay: "600ms",
  },
  illustrationLine: {
    animationName: linePulse,
    animationIterationCount: "infinite",
    animationTimingFunction: "ease-in-out",
    animationDuration: "1800ms",
  },
  illustrationLineDelay1: { animationDelay: "0ms" },
  illustrationLineDelay2: { animationDelay: "120ms" },
  illustrationLineDelay3: { animationDelay: "240ms" },
  illustrationLineDelay4: { animationDelay: "360ms" },
  illustrationLineDelay5: { animationDelay: "480ms" },
  illustrationLineDelay6: { animationDelay: "600ms" },
  progressField: {
    alignSelf: "stretch",
    boxSizing: "border-box",
    paddingLeft: tokens.spacingHorizontalM,
    paddingRight: tokens.spacingHorizontalM,
  },
  primaryButton: {
    boxSizing: "border-box",
  },
});
