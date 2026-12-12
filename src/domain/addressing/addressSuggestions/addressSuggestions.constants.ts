/** Reason given when an insert-only suggestion carries no anchor text. */
export const EMPTY_ANCHOR_MESSAGE = "Insert-only suggestions require anchor text";
/** Reason given when the anchor is not in the paragraph context. */
export const NOT_FOUND_MESSAGE = "Anchor no encontrado en el contexto";
/** Reason given when the anchor appears more than once in the paragraph. */
export const AMBIGUOUS_MESSAGE = "El texto aparece varias veces en el párrafo.";
/** Reason given when another suggestion claims the same text. */
export const CONFLICT_MESSAGE = "En conflicto con otra sugerencia del mismo texto.";
/** Reason given when a change would span paragraphs. */
export const UNSUPPORTED_PARAGRAPH_EDIT_MESSAGE =
  "Los cambios entre párrafos aún no se pueden aplicar.";
/** Separator placed between paragraphs in the text sent for analysis. */
export const PARAGRAPH_SEPARATOR = "\n\n";
/** Marker that stands for a paragraph indent in the analyzed text. */
export const INDENT_MARK = "\t";
