/** Stable heading id wired into the analysis-progress hero section. */
export const ANALYSIS_PROGRESS_TITLE_ID = "analysis-progress-hero-title";

/** Keyframes that wiggle the illustration wand. */
export const wandWiggle = {
  "0%, 100%": { transform: "rotate(-6deg)" },
  "50%": { transform: "rotate(6deg)" },
};

/** Keyframes that pulse an illustration sparkle faster than the empty state. */
export const sparklePulseFast = {
  "0%, 100%": { opacity: 0.4, transform: "scale(0.85)" },
  "50%": { opacity: 1, transform: "scale(1.2)" },
};

/** Keyframes that pulse an illustration text line. */
export const linePulse = {
  "0%, 100%": { opacity: 0.18 },
  "50%": { opacity: 0.42 },
};
