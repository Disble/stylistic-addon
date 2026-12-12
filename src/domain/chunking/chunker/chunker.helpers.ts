/**
 * Finds the length of the paragraph separator at a given position in the
 * original text. Accounts for `\r\n` vs `\n` line endings and multiple
 * blank lines.
 */
export function findSeparatorLength(text: string, offset: number): number {
  let length = 0;
  let i = offset;
  while (i < text.length) {
    if (text[i] === "\r" || text[i] === "\n" || text[i] === " " || text[i] === "\t") {
      length++;
      i++;
    } else {
      break;
    }
  }
  return length;
}
