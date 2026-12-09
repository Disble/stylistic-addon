import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { WordCustomXmlReviewLedgerAdapter } from "../WordCustomXmlReviewLedgerAdapter";
import { encodeReviewLedgerXml } from "../WordCustomXmlReviewLedgerAdapter.helpers";
import { REVIEW_LEDGER_XML_NAMESPACE } from "../WordCustomXmlReviewLedgerAdapter.constants";
import { installCustomXmlStore } from "./WordCustomXmlLedgerTestHelper";
import type { ReviewLedgerSnapshot } from "../../../../domain/review/ReviewLedger.types";

const ledger = (id: string): ReviewLedgerSnapshot => ({
  schemaVersion: 1,
  entries: [
    {
      analysisId: "analysis-1",
      recordedAt: "2026-12-09T10:00:00.000Z",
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
      review: { kind: "pending" },
    },
  ],
});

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

  it("keeps one part when duplicates exist (for example after merging documents)", async () => {
    const { parts } = installCustomXmlStore([
      {
        id: "a",
        namespaceUri: REVIEW_LEDGER_XML_NAMESPACE,
        xml: encodeReviewLedgerXml(ledger("a")),
      },
      {
        id: "b",
        namespaceUri: REVIEW_LEDGER_XML_NAMESPACE,
        xml: encodeReviewLedgerXml(ledger("b")),
      },
    ]);

    await expect(adapter.load()).resolves.toEqual({ status: "loaded", snapshot: ledger("a") });
    await adapter.save(ledger("c"));

    expect(parts.map((part) => part.id)).toEqual(["a"]);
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
