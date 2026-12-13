/** Colors of the illustration: the logo's blues and its amber star, which are art rather than UI chrome. */
export const QUILL_ART = {
  halo: "#F3F8FE",
  paper: "#FFFFFF",
  paperStroke: "#96C6FA",
  fold: "#B4D6FA",
  line: "#CFE4FA",
  ink: "#0F6CBD",
  amber: "#D9984F",
  quillFrom: "#0B47C2",
  quillTo: "#4C9BF2",
  swooshFrom: "#0F6CBD",
  swooshTo: "#B4D6FA",
} as const;

/** The four lines of the page the quill inks while it writes: x, y of the line and its length. */
export const INK_LINES: ReadonlyArray<{ y: number; length: number }> = [
  { y: 82, length: 68 },
  { y: 100, length: 62 },
  { y: 118, length: 68 },
  { y: 136, length: 68 },
];

/** Size of the stage at full scale, in drawing units. */
export const STAGE_SIZE = { width: 320, height: 236 } as const;

/** Four-pointed star used for the nib and the corner twinkle. */
export const STAR_PATH = "M0 -9 L2.4 -2.4 L9 0 L2.4 2.4 L0 9 L-2.4 2.4 L-9 0 L-2.4 -2.4 Z";

/** Outline of the quill feather. */
export const FEATHER_PATH =
  "M0 0 C 4 -18, 12 -44, 28 -68 C 42 -88, 62 -102, 88 -110 C 84 -94, 78 -84, 70 -74 C 76 -74, 80 -74, 83 -72 C 72 -58, 62 -48, 50 -40 C 56 -40, 60 -40, 63 -38 C 48 -24, 30 -12, 8 -4 Z";

/** Keyframes of the quill writing four lines in turn and resting at the end. */
export const WRITE_KEYFRAMES = {
  "0%": { transform: "translate(128px, 82px)" },
  "18%": { transform: "translate(196px, 82px)" },
  "21%": { transform: "translate(128px, 100px)" },
  "39%": { transform: "translate(190px, 100px)" },
  "42%": { transform: "translate(128px, 118px)" },
  "60%": { transform: "translate(196px, 118px)" },
  "63%": { transform: "translate(128px, 136px)" },
  "81%": { transform: "translate(196px, 136px)" },
  "88%, 95%": { transform: "translate(214px, 120px)" },
  "100%": { transform: "translate(128px, 82px)" },
};

/** Keyframes of the quill reading four lines in turn. */
export const READ_KEYFRAMES = {
  "0%": { transform: "translate(124px, 72px)" },
  "18%, 24%": { transform: "translate(200px, 72px)" },
  "27%": { transform: "translate(124px, 90px)" },
  "43%, 49%": { transform: "translate(194px, 90px)" },
  "52%": { transform: "translate(124px, 108px)" },
  "70%, 76%": { transform: "translate(200px, 108px)" },
  "79%": { transform: "translate(124px, 126px)" },
  "97%, 100%": { transform: "translate(200px, 126px)" },
};

/** Keyframes of the quill's slight sway. */
export const BOB_KEYFRAMES = {
  "0%, 100%": { transform: "rotate(-5deg)" },
  "50%": { transform: "rotate(4deg)" },
};

/** Keyframes of the band that follows the line being read. */
export const BAND_KEYFRAMES = {
  "0%, 25%": { transform: "translateY(0)" },
  "27%, 50%": { transform: "translateY(18px)" },
  "52%, 77%": { transform: "translateY(36px)" },
  "79%, 100%": { transform: "translateY(54px)" },
};

/** Keyframes of the line that sweeps down the page while the answer is checked. */
export const SWEEP_KEYFRAMES = {
  "0%": { transform: "translateY(0)", opacity: 0 },
  "15%": { opacity: 1 },
  "85%": { opacity: 1 },
  "100%": { transform: "translateY(128px)", opacity: 0 },
};

/** Keyframes that draw each ink line in turn over the writing loop; every line fades at its end. */
export const INK_KEYFRAMES = [
  {
    "0%": { strokeDashoffset: 68, opacity: 1 },
    "18%": { strokeDashoffset: 0 },
    "94%": { opacity: 1 },
    "100%": { strokeDashoffset: 0, opacity: 0 },
  },
  {
    "0%, 21%": { strokeDashoffset: 62, opacity: 1 },
    "39%": { strokeDashoffset: 0 },
    "94%": { opacity: 1 },
    "100%": { strokeDashoffset: 0, opacity: 0 },
  },
  {
    "0%, 42%": { strokeDashoffset: 68, opacity: 1 },
    "60%": { strokeDashoffset: 0 },
    "94%": { opacity: 1 },
    "100%": { strokeDashoffset: 0, opacity: 0 },
  },
  {
    "0%, 63%": { strokeDashoffset: 68, opacity: 1 },
    "81%": { strokeDashoffset: 0 },
    "94%": { opacity: 1 },
    "100%": { strokeDashoffset: 0, opacity: 0 },
  },
];
