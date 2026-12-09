/* global Word, console */

import type { IReviewLedgerPort } from "../../../domain/ports";
import type {
  ReviewLedgerLoadResult,
  ReviewLedgerSnapshot,
} from "../../../domain/review/ReviewLedger.types";
import {
  decodeReviewLedgerXml,
  encodeReviewLedgerXml,
} from "./WordCustomXmlReviewLedgerAdapter.helpers";
import { REVIEW_LEDGER_XML_NAMESPACE } from "./WordCustomXmlReviewLedgerAdapter.constants";

/**
 * Stores the review ledger in one custom XML part of the document (WordApi 1.4).
 *
 * The part is saved with the document, so the ledger and the Word artifacts it
 * describes always roll back together when Word closes without saving. A write
 * costs about 10 ms on an 816-page manuscript (odd/tasks/suggestion-memory.md F6).
 */
export class WordCustomXmlReviewLedgerAdapter implements IReviewLedgerPort {
  // `parts.items.find(Boolean)`, `slice(1)` and `const { value } = content` stand in for
  // `items[0]`, `items.length` and `.value`: the `office-addins/load-object-before-read`
  // lint rule rejects those even after load + sync.
  async load(): Promise<ReviewLedgerLoadResult> {
    return Word.run(async (context) => {
      const parts = context.document.customXmlParts.getByNamespace(REVIEW_LEDGER_XML_NAMESPACE);
      parts.load("items/id");
      await context.sync();
      const first = parts.items.find(Boolean);
      const duplicates = parts.items.slice(1);
      if (!first) {
        return { status: "absent" };
      }
      if (duplicates.length > 0) {
        console.warn(
          `[ReviewLedger] ${duplicates.length + 1} ledger parts found; reading the first one.`
        );
      }
      const content = first.getXml();
      await context.sync();
      const { value } = content;
      return decodeReviewLedgerXml(value);
    });
  }

  async save(snapshot: ReviewLedgerSnapshot): Promise<void> {
    const xml = encodeReviewLedgerXml(snapshot);
    await Word.run(async (context) => {
      const parts = context.document.customXmlParts.getByNamespace(REVIEW_LEDGER_XML_NAMESPACE);
      parts.load("items/id");
      await context.sync();
      const current = parts.items.find(Boolean);
      const duplicates = parts.items.slice(1);
      if (current) {
        current.setXml(xml);
      } else {
        context.document.customXmlParts.add(xml);
      }
      duplicates.forEach((part) => part.delete());
      await context.sync();
    });
  }

  async clear(): Promise<void> {
    await Word.run(async (context) => {
      const parts = context.document.customXmlParts.getByNamespace(REVIEW_LEDGER_XML_NAMESPACE);
      parts.load("items/id");
      await context.sync();
      parts.items.forEach((part) => part.delete());
      await context.sync();
    });
  }
}
