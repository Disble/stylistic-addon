import type {
  AddressedSuggestion,
  SnapshotParagraph,
} from "../../../../domain/addressing/DocumentSnapshot.types";
import { stripParagraphMark } from "../../WordTextSourceAdapter";
import {
  AMBIGUOUS,
  PARAGRAPH_CHANGED,
  UNSEARCHABLE_TARGET,
} from "./ParagraphTargetLocator.constants";
import { stringifyUnknownError } from "../../../../infrastructure/errors/UnknownError.helpers";
import { findOccurrencePosition, splitIntoSearchPieces } from "./ParagraphTargetLocator.helpers";
import type {
  BindFailure,
  BoundTarget,
  PiecePlace,
  SearchPiece,
} from "./ParagraphTargetLocator.types";

/**
 * Turns the addresses of one paragraph into exact Word ranges.
 *
 * The paragraph is fetched by its key and must read exactly as the snapshot
 * did; otherwise none of its targets is bound. A target is the n-th hit of a
 * search inside that paragraph, n being its place among the occurrences of its
 * text in the snapshot, and only when Word finds as many as the snapshot holds.
 * Nothing in the document is changed here.
 */
export class ParagraphTargetLocator {
  /** Binds every target of `paragraph`; call it before any of them is applied. */
  async bind(
    context: Word.RequestContext,
    paragraph: SnapshotParagraph,
    targets: AddressedSuggestion[]
  ): Promise<BoundTarget[]> {
    const wordParagraph = context.document.getParagraphByUniqueLocalId(paragraph.key);
    wordParagraph.load("text");
    const currentReading = paragraph.pendingChanges
      ? wordParagraph.getReviewedText("Current")
      : undefined;
    try {
      await context.sync();
    } catch (error) {
      if (!stringifyUnknownError(error).includes("ItemNotFound")) {
        throw error;
      }
      return this.failAll(targets, PARAGRAPH_CHANGED);
    }

    const text = currentReading ? stripParagraphMark(currentReading.value) : wordParagraph.text;
    if (text !== paragraph.text) {
      return this.failAll(targets, PARAGRAPH_CHANGED);
    }

    const bound: BoundTarget[] = [];
    for (const target of targets) {
      bound.push(await this.bindTarget(context, wordParagraph, paragraph, target));
    }
    return bound;
  }

  /** Binds one target from its search pieces: one range, or head joined to tail. */
  private async bindTarget(
    context: Word.RequestContext,
    wordParagraph: Word.Paragraph,
    paragraph: SnapshotParagraph,
    target: AddressedSuggestion
  ): Promise<BoundTarget> {
    const ranges: Word.Range[] = [];
    for (const piece of splitIntoSearchPieces(target)) {
      const piecePlace = await this.bindPiece(context, wordParagraph, paragraph, piece);
      if (piecePlace.failure) {
        return { target, failure: piecePlace.failure };
      }
      ranges.push(piecePlace.range);
    }
    if (ranges.length === 1) {
      return { target, range: ranges[0] };
    }

    const span = ranges[0].expandTo(ranges[1]);
    const spanText = await this.readTexts(context, [span], paragraph.pendingChanges);
    return spanText[0] === target.targetText
      ? { target, range: span }
      : { target, failure: AMBIGUOUS };
  }

  /** Finds the hit of `piece` that sits at its snapshot offset. */
  private async bindPiece(
    context: Word.RequestContext,
    wordParagraph: Word.Paragraph,
    paragraph: SnapshotParagraph,
    piece: SearchPiece
  ): Promise<PiecePlace> {
    const position = findOccurrencePosition(piece.text, paragraph.text, piece.offset);
    if (!position) {
      return { failure: AMBIGUOUS };
    }

    const found = wordParagraph.search(piece.text, { matchCase: true, matchWholeWord: false });
    found.load("items");
    try {
      await context.sync();
    } catch (error) {
      if (!stringifyUnknownError(error).includes("SearchStringInvalidOrTooLong")) {
        throw error;
      }
      return { failure: UNSEARCHABLE_TARGET };
    }

    // A hit inside deleted text reads as nothing in the current reading, so
    // the hits that read as the piece are the occurrences the snapshot counted.
    const texts = await this.readTexts(context, found.items, paragraph.pendingChanges);
    const hits = found.items.filter((_, index) => texts[index] === piece.text);
    return hits.length === position.total
      ? { range: hits[position.index] }
      : { failure: AMBIGUOUS };
  }

  /** Reads ranges the way the snapshot read their paragraph. */
  private async readTexts(
    context: Word.RequestContext,
    ranges: Word.Range[],
    pendingChanges: boolean
  ): Promise<string[]> {
    if (!pendingChanges) {
      ranges.forEach((range) => range.load("text"));
      await context.sync();
      return ranges.map((range) => range.text);
    }
    const readings = ranges.map((range) => range.getReviewedText("Current"));
    await context.sync();
    return readings.map((reading) => reading.value);
  }

  /** Gives every target of the paragraph the same failure. */
  private failAll(targets: AddressedSuggestion[], failure: BindFailure): BoundTarget[] {
    return targets.map((target) => ({ target, failure }));
  }
}
