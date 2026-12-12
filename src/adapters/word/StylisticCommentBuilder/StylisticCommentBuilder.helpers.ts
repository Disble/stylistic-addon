/**
 * Normalizes Word comment text line endings so identification logic is stable
 * across host-specific `\n`, `\r\n`, and `\r` representations.
 */
export function normalizeCommentContent(content: string | undefined): string {
  return (content ?? "").replace(/\r\n?/g, "\n");
}
