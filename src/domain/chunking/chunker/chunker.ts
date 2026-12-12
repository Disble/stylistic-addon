/* global console */

/**
 * Text chunking module — splits document text into sized chunks at paragraph
 * boundaries for sequential delivery to the Mastra editorial workflow.
 *
 * Design constraints:
 * - Never splits mid-paragraph (preserves semantic context for the AI).
 * - Paragraphs exceeding `maxChunkSize` are sent as-is (backend must handle).
 * - Small documents (< maxChunkSize) produce a single chunk.
 * - Pure function with no side effects — depends only on domain types.
 *
 * @module chunker
 */

import type { TextChunk } from "../TextChunk.types";
import { PARAGRAPH_SEPARATOR } from "./chunker.constants";
import { findSeparatorLength } from "./chunker.helpers";

/**
 * Splits a document's full text into chunks that respect paragraph boundaries.
 *
 * Paragraphs are accumulated into a chunk until adding the next paragraph
 * would exceed `maxChunkSize`. At that point, the current chunk is finalized
 * and a new one begins.
 *
 * @param text         - The full document text.
 * @param maxChunkSize - Maximum characters per chunk. Callers supply it from configuration.
 * @returns An array of {@link TextChunk} objects with positional metadata.
 *          Returns an empty array if `text` is empty or whitespace-only.
 */
export function splitText(text: string, maxChunkSize: number): TextChunk[] {
  console.log(`✂️ [Chunker] splitText: ${text.length} chars, maxChunkSize: ${maxChunkSize}`);
  if (!text || text.trim().length === 0) {
    return [];
  }

  const paragraphs = text.split(PARAGRAPH_SEPARATOR);
  const chunks: TextChunk[] = [];
  let currentParts: string[] = [];
  let currentLength = 0;
  let currentOffset = 0;

  for (const paragraph of paragraphs) {
    const separatorLength = currentLength > 0 ? 2 : 0;
    const wouldExceed =
      currentLength > 0 && currentLength + separatorLength + paragraph.length > maxChunkSize;

    if (wouldExceed) {
      chunks.push({
        text: currentParts.join("\n\n"),
        index: chunks.length,
        total: 0,
        startOffset: currentOffset,
      });

      currentOffset += currentLength;
      currentOffset += findSeparatorLength(text, currentOffset);
      currentParts = [paragraph];
      currentLength = paragraph.length;
    } else {
      if (currentParts.length > 0) {
        currentLength += separatorLength;
      }
      currentParts.push(paragraph);
      currentLength += paragraph.length;
    }
  }

  // Non-blank text always yields at least one paragraph, so the last chunk is never empty here.
  chunks.push({
    text: currentParts.join("\n\n"),
    index: chunks.length,
    total: 0,
    startOffset: currentOffset,
  });

  // A trailing empty paragraph that lands on the size boundary would become an
  // empty chunk, which the backend rejects; drop it and renumber.
  const nonEmptyChunks = chunks.filter((chunk) => chunk.text.length > 0);
  nonEmptyChunks.forEach((chunk, index) => {
    chunk.index = index;
    chunk.total = nonEmptyChunks.length;
  });

  console.log(`✂️ [Chunker] ${nonEmptyChunks.length} chunk(s) generados`);
  return nonEmptyChunks;
}
