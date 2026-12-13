/** Keyframes of an element that rises a little and fades in. */
export const ENTER_KEYFRAMES = {
  from: { transform: "translateY(6px)", opacity: 0 },
  to: { transform: "none", opacity: 1 },
};

/** Keyframes of a small mark that pops in from the middle. */
export const APPEAR_KEYFRAMES = {
  from: { transform: "scale(0.6)", opacity: 0 },
  to: { transform: "scale(1)", opacity: 1 },
};

/** Keyframes of a star that grows, turns and fades in a loop. */
export const TWINKLE_KEYFRAMES = {
  "0%, 100%": { transform: "scale(0.7) rotate(0deg)", opacity: 0.7 },
  "50%": { transform: "scale(1.15) rotate(45deg)", opacity: 1 },
};

/** Keyframes of a ring that grows and fades around the active journey node. */
export const RIPPLE_KEYFRAMES = {
  "0%": { transform: "scale(1)", opacity: 0.55 },
  "100%": { transform: "scale(1.6)", opacity: 0 },
};

/** Keyframes of a notice that slides in from the left. */
export const CHIP_KEYFRAMES = {
  from: { transform: "translateX(-14px)", opacity: 0 },
  to: { transform: "none", opacity: 1 },
};

/** Keyframes of a banner that folds away: it collapses its height and fades. */
export const FOLD_KEYFRAMES = {
  from: { maxHeight: "90px", opacity: 1 },
  to: {
    maxHeight: "0",
    opacity: 0,
    paddingTop: "0",
    paddingBottom: "0",
    marginBottom: "-12px",
  },
};

/** Keyframes of a ring that turns around once, over and over. */
export const ORBIT_KEYFRAMES = {
  to: { transform: "rotate(360deg)" },
};

/** Easing the waiting screen uses for entrances. */
export const ENTER_EASING = "cubic-bezier(0.22, 1, 0.36, 1)";

/** Style rule that switches every animation and transition off for people who ask for less motion. */
export const WHEN_REDUCED_MOTION = {
  "@media (prefers-reduced-motion: reduce)": {
    animationName: "none",
    transitionProperty: "none",
  },
} as const;
