import { AMBIGUOUS_MESSAGE } from "../../../domain/addressing/addressSuggestions.constants";
import type { BindFailure } from "./ParagraphTargetLocator.types";

/** Longest text one piece of a Word search may hold; Word rejects 256 and more. */
export const SEARCH_PIECE_LENGTH = 200;

/** Longest target bound with a single search. */
export const WORD_SEARCH_LIMIT = 255;

export const PARAGRAPH_CHANGED_MESSAGE = "El párrafo cambió. Vuelve a analizarlo.";
export const UNSEARCHABLE_TARGET_MESSAGE = "Word no puede buscar el texto de la sugerencia";

export const PARAGRAPH_CHANGED: BindFailure = {
  reason: "paragraph-changed",
  message: PARAGRAPH_CHANGED_MESSAGE,
};
export const AMBIGUOUS: BindFailure = { reason: "ambiguous", message: AMBIGUOUS_MESSAGE };
export const UNSEARCHABLE_TARGET: BindFailure = {
  reason: "command-error",
  message: UNSEARCHABLE_TARGET_MESSAGE,
};
