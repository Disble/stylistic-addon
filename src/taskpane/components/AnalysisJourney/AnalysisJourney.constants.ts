/** Drawing of each node's icon, as the stroke paths of a 16 x 16 box. */
export const JOURNEY_ICONS: Readonly<Record<string, readonly string[]>> = {
  text: ["M3 3h10v4H3z", "M3 9h10v4H3z", "M5.5 5h.01M5.5 11h.01"],
  checks: ["M3 4.5h7M3 8h7M3 11.5h4", "M10 11.5l1.5 1.5 2.5-3"],
  instructions: [
    "M3 5h10M3 11h10",
    "M7.6 5a1.6 1.6 0 1 1-3.2 0 1.6 1.6 0 0 1 3.2 0z",
    "M11.6 11a1.6 1.6 0 1 1-3.2 0 1.6 1.6 0 0 1 3.2 0z",
  ],
  correction: ["M3.5 13 C5 8.5, 8 5, 13 3 C12.5 7, 10 10, 5.5 11.5", "M3.5 13 L7 9.5"],
  location: ["M3 5l1.5 1.5L7 4M3 11l1.5 1.5L7 10M9.5 5.2h3.5M9.5 11.2h3.5"],
  marking: ["M5 2.5h4.5l3 3v8h-7.5z", "M9.5 2.5v3h3M7 9h3.5M7 11.5h2.5"],
};
