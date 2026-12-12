import type { AddressedSuggestion } from "../../../../domain/addressing/DocumentSnapshot.types";
import { SEARCH_PIECE_LENGTH, WORD_SEARCH_LIMIT } from "./ParagraphTargetLocator.constants";
import type { OccurrencePosition, SearchPiece } from "./ParagraphTargetLocator.types";

/**
 * Says which non-overlapping occurrence of `piece` starts at `offset` of
 * `text`, counting the way Word's search does: left to right, each match
 * starting after the previous one ends. `undefined` when no such occurrence
 * starts there.
 */
export function findOccurrencePosition(
  piece: string,
  text: string,
  offset: number
): OccurrencePosition | undefined {
  const starts: number[] = [];
  let start = text.indexOf(piece);
  while (start >= 0) {
    starts.push(start);
    start = text.indexOf(piece, start + piece.length);
  }
  const index = starts.indexOf(offset);
  return index < 0 ? undefined : { index, total: starts.length };
}

/**
 * The texts to search for one target: the target itself, or its head and its
 * tail when it is longer than a Word search accepts.
 */
export function splitIntoSearchPieces({ address, targetText }: AddressedSuggestion): SearchPiece[] {
  if (targetText.length <= WORD_SEARCH_LIMIT) {
    return [{ text: targetText, offset: address.offset }];
  }
  return [
    { text: targetText.slice(0, SEARCH_PIECE_LENGTH), offset: address.offset },
    {
      text: targetText.slice(-SEARCH_PIECE_LENGTH),
      offset: address.offset + address.length - SEARCH_PIECE_LENGTH,
    },
  ];
}
