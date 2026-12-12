import type { AddressedSuggestion } from "../../../../domain/addressing/DocumentSnapshot.types";
import type { SuggestionApplicationFailureReason } from "../../../../domain/DocumentApplication.types";

/** A stretch of the target searched on its own, with its place in the paragraph. */
export type SearchPiece = {
  text: string;
  /** Offset of the piece in the paragraph's snapshot text. */
  offset: number;
};

/** Which non-overlapping occurrence of a text an offset is, and how many there are. */
export type OccurrencePosition = {
  index: number;
  total: number;
};

/** Why a target could not be turned into one exact range. */
export type BindFailure = {
  reason: Extract<
    SuggestionApplicationFailureReason,
    "paragraph-changed" | "ambiguous" | "command-error"
  >;
  message: string;
};

/** A target with the exact range it applies to, or the reason it has none. */
export type BoundTarget =
  | { target: AddressedSuggestion; range: Word.Range; failure?: undefined }
  | { target: AddressedSuggestion; range?: undefined; failure: BindFailure };

/** The range of one search piece, or the reason it has none. */
export type PiecePlace =
  | { range: Word.Range; failure?: undefined }
  | { range?: undefined; failure: BindFailure };
