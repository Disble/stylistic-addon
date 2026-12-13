/** Editorial categories the add-in knows, in the fixed order a tally lists them. */
export const KNOWN_CATEGORIES: ReadonlyArray<{ key: string; label: string }> = [
  { key: "estilo", label: "Estilo" },
  { key: "puntuacion", label: "Puntuación" },
  { key: "lexico", label: "Léxico" },
  { key: "gramatica", label: "Gramática" },
  { key: "tipografia", label: "Tipografía" },
  { key: "ortografia", label: "Ortografía" },
];

/** Combining diacritical marks, removed once a category is decomposed. */
export const CATEGORY_DIACRITIC_PATTERN = /[\u0300-\u036f]/g;
