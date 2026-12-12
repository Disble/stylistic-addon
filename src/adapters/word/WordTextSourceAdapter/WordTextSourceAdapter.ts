import { buildAnalysisText } from "../../../domain/addressing/buildAnalysisText";
import type { SnapshotParagraph } from "../../../domain/addressing/DocumentSnapshot.types";
import type { TextSource } from "../../../domain/TextSource.types";
import { PARAGRAPH_LOAD_FIELDS } from "./WordTextSourceAdapter.constants";
import { shouldPrefixIndent, stripParagraphMark } from "./WordTextSourceAdapter.helpers";
import { WordDocumentIdentityAdapter } from "../WordDocumentIdentityAdapter";

/**
 * Reads the paragraphs to analyze and the text derived from them.
 *
 * The scope is the paragraphs of the selection when it holds text, else the
 * paragraphs of the body. A paragraph with pending tracked changes is read as
 * if they were accepted; reading that way costs about 100 ms per paragraph, so
 * every other paragraph is read through `text`, which is the same reading.
 */
export class WordTextSourceAdapter {
  constructor(
    private readonly documentIdentityAdapter: WordDocumentIdentityAdapter = new WordDocumentIdentityAdapter()
  ) {}

  /** Takes the snapshot of the paragraphs in scope and derives the analysis text. */
  async getTextToAnalyze(): Promise<TextSource> {
    console.log("📖 [WordAdapter] Resolviendo texto a analizar...");
    const documentUuid = await this.documentIdentityAdapter.getDocumentUuid();
    const documentTitle = this.documentIdentityAdapter.getDocumentTitle();
    return Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();

      const selectedText = selection.text;
      const isSelection = selectedText.trim().length > 0;
      const scope = isSelection ? selection : context.document.body;
      const paragraphs = scope.paragraphs;
      paragraphs.load(PARAGRAPH_LOAD_FIELDS);
      // The selection's paragraphs are whole paragraphs, so their pending
      // changes are read over their whole extent, not over the selected part.
      const changes = paragraphs
        .getFirst()
        .getRange("Whole")
        .expandTo(paragraphs.getLast().getRange("Whole"))
        .getTrackedChanges();
      changes.load("items");
      await context.sync();

      const changedParagraphs = changes.items.map((change) => {
        const inChange = change.getRange().paragraphs;
        inChange.load("items/uniqueLocalId");
        return inChange;
      });
      await context.sync();
      const keysWithPendingChanges = new Set(
        changedParagraphs.flatMap((inChange) => inChange.items.map((item) => item.uniqueLocalId))
      );

      const currentReadings = new Map(
        paragraphs.items
          .filter((paragraph) => keysWithPendingChanges.has(paragraph.uniqueLocalId))
          .map((paragraph) => [paragraph.uniqueLocalId, paragraph.getReviewedText("Current")])
      );
      await context.sync();

      const snapshot = {
        paragraphs: paragraphs.items.map((paragraph): SnapshotParagraph => {
          const currentReading = currentReadings.get(paragraph.uniqueLocalId);
          return {
            key: paragraph.uniqueLocalId,
            text: currentReading ? stripParagraphMark(currentReading.value) : paragraph.text,
            indented: shouldPrefixIndent(paragraph),
            pendingChanges: currentReading !== undefined,
          };
        }),
      };
      const text = buildAnalysisText(snapshot).text;
      console.log(
        `📖 [WordAdapter] ${isSelection ? "Selección activa" : "Documento completo"} — ${text.length} chars, ${snapshot.paragraphs.length} párrafo(s)`
      );
      return { text, isSelection, documentUuid, documentTitle, snapshot };
    });
  }
}
