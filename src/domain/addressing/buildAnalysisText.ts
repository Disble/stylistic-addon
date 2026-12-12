import {
  INDENT_MARK,
  PARAGRAPH_SEPARATOR,
} from "./addressSuggestions/addressSuggestions.constants";
import type {
  AnalysisText,
  AnalysisTextParagraph,
  DocumentSnapshot,
} from "./DocumentSnapshot.types";

/**
 * Derives the text sent to analysis from the snapshot: a tab before an
 * indented paragraph that does not already start with one, paragraphs joined
 * by a blank line. Also reports where each paragraph's own text sits in it.
 */
export function buildAnalysisText(snapshot: DocumentSnapshot): AnalysisText {
  let text = "";
  const paragraphs: AnalysisTextParagraph[] = [];

  snapshot.paragraphs.forEach((paragraph, index) => {
    if (index > 0) {
      text += PARAGRAPH_SEPARATOR;
    }
    if (
      paragraph.indented &&
      paragraph.text.length > 0 &&
      !paragraph.text.startsWith(INDENT_MARK)
    ) {
      text += INDENT_MARK;
    }
    const start = text.length;
    text += paragraph.text;
    paragraphs.push({ key: paragraph.key, start, end: text.length });
  });

  return { text, paragraphs };
}
