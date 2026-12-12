import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { WordCustomXmlReviewLedgerAdapter } from "../WordCustomXmlReviewLedgerAdapter";
import { encodeReviewLedgerXml } from "../WordCustomXmlReviewLedgerAdapter.helpers";
import { REVIEW_LEDGER_XML_NAMESPACE } from "../WordCustomXmlReviewLedgerAdapter.constants";
import { installCustomXmlStore } from "../../__tests__/WordCustomXmlLedgerTestHelper";
import type {
  LedgerReviewRecord,
  ReviewLedgerLoadResult,
  ReviewLedgerSnapshot,
} from "../../../../../domain/review/ReviewLedger";

/** Builds a ledger snapshot with one entry recorded at the given time and review state. */
const ledger = (
  id: string,
  recordedAt = "2026-12-09T10:00:00.000Z",
  review: LedgerReviewRecord = { kind: "pending" }
): ReviewLedgerSnapshot => ({
  schemaVersion: 1,
  entries: [
    {
      analysisId: "analysis-1",
      recordedAt,
      isSelection: false,
      suggestion: {
        id,
        context: "la respuesta de eso",
        anchor: "de",
        suggestedText: "a",
        justification: "Régimen.",
        category: "gramática",
        severity: "medium",
        type: "track-change",
      },
      review,
    },
  ],
});

/** Builds a stored custom XML part holding one ledger snapshot. */
const ledgerPart = (id: string, snapshot: ReviewLedgerSnapshot) => ({
  id,
  namespaceUri: REVIEW_LEDGER_XML_NAMESPACE,
  xml: encodeReviewLedgerXml(snapshot),
});

/** Lists the suggestion ids a ledger load returned. */
const loadedIds = (result: ReviewLedgerLoadResult) =>
  result.status === "loaded"
    ? result.snapshot.entries.map((entry) => `${entry.suggestion.id}:${entry.review.kind}`)
    : result;

/** Custom XML part that does not belong to the ledger. */
const otherPart = {
  id: "foreign",
  namespaceUri: "urn:someone-else",
  xml: '<x xmlns="urn:someone-else"/>',
};

describe("WordCustomXmlReviewLedgerAdapter", () => {
  let adapter: WordCustomXmlReviewLedgerAdapter;

  beforeEach(() => {
    adapter = new WordCustomXmlReviewLedgerAdapter();
    vi.spyOn(console, "warn").mockImplementation(() => {});
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("reports an absent ledger when the document has no ledger part", async () => {
    installCustomXmlStore([otherPart]);

    await expect(adapter.load()).resolves.toEqual({ status: "absent" });
  });

  it("creates the part on first save and reads it back", async () => {
    const { parts } = installCustomXmlStore([otherPart]);

    await adapter.save(ledger("s1"));

    expect(parts.map((part) => part.namespaceUri)).toEqual([
      "urn:someone-else",
      REVIEW_LEDGER_XML_NAMESPACE,
    ]);
    await expect(adapter.load()).resolves.toEqual({ status: "loaded", snapshot: ledger("s1") });
  });

  it("rewrites the existing part instead of adding another", async () => {
    const { parts } = installCustomXmlStore([
      {
        id: "ledger",
        namespaceUri: REVIEW_LEDGER_XML_NAMESPACE,
        xml: encodeReviewLedgerXml(ledger("old")),
      },
    ]);

    await adapter.save(ledger("new"));

    expect(parts).toHaveLength(1);
    await expect(adapter.load()).resolves.toEqual({ status: "loaded", snapshot: ledger("new") });
  });

  it("reads every ledger part, oldest analysis first, when duplicates exist (for example after merging documents)", async () => {
    installCustomXmlStore([
      ledgerPart("a", ledger("late", "2026-12-09T12:00:00.000Z")),
      ledgerPart("b", ledger("early", "2026-12-08T12:00:00.000Z")),
    ]);

    const loaded = await adapter.load();

    expect(loadedIds(loaded)).toEqual(["early:pending", "late:pending"]);
  });

  it("keeps the first part's copy of a suggestion stored in several parts", async () => {
    installCustomXmlStore([
      ledgerPart("a", ledger("s1", undefined, { kind: "resolved", action: "accept" })),
      ledgerPart("b", ledger("s1")),
    ]);

    const loaded = await adapter.load();

    expect(loadedIds(loaded)).toEqual(["s1:resolved"]);
  });

  it("collapses the duplicates into one part only after writing the merged ledger", async () => {
    const { parts } = installCustomXmlStore([
      ledgerPart("a", ledger("a")),
      ledgerPart("b", ledger("b")),
    ]);
    const loaded = await adapter.load();

    await adapter.save(loaded.status === "loaded" ? loaded.snapshot : ledger("unexpected"));

    expect(parts.map((part) => part.id)).toEqual(["a"]);
    expect(loadedIds(await adapter.load())).toEqual(["a:pending", "b:pending"]);
  });

  it("reports a duplicate part it cannot read instead of dropping it", async () => {
    installCustomXmlStore([
      ledgerPart("a", ledger("a")),
      { id: "b", namespaceUri: REVIEW_LEDGER_XML_NAMESPACE, xml: "<broken/>" },
    ]);

    await expect(adapter.load()).resolves.toEqual({
      status: "unreadable",
      reason: "missing reviewLedger root element",
    });
  });

  it("passes through an unsupported version so callers never overwrite it", async () => {
    installCustomXmlStore([
      {
        id: "ledger",
        namespaceUri: REVIEW_LEDGER_XML_NAMESPACE,
        xml: encodeReviewLedgerXml({ ...ledger("s1"), schemaVersion: 7 }),
      },
    ]);

    await expect(adapter.load()).resolves.toEqual({ status: "unsupported", schemaVersion: 7 });
  });

  it("clears only the ledger parts", async () => {
    const { parts } = installCustomXmlStore([
      otherPart,
      {
        id: "ledger",
        namespaceUri: REVIEW_LEDGER_XML_NAMESPACE,
        xml: encodeReviewLedgerXml(ledger("s1")),
      },
    ]);

    await adapter.clear();

    expect(parts.map((part) => part.id)).toEqual(["foreign"]);
    await expect(adapter.load()).resolves.toEqual({ status: "absent" });
  });
});
