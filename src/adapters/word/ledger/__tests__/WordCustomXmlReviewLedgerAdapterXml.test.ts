import { describe, expect, it } from "vitest";

import {
  decodeReviewLedgerXml,
  encodeReviewLedgerXml,
} from "../WordCustomXmlReviewLedgerAdapter.helpers";
import { REVIEW_LEDGER_XML_NAMESPACE } from "../WordCustomXmlReviewLedgerAdapter.constants";
import type { ReviewLedgerSnapshot } from "../../../../domain/review/ReviewLedger.types";

function snapshot(text: string): ReviewLedgerSnapshot {
  return {
    schemaVersion: 1,
    entries: [
      {
        analysisId: "analysis-1",
        recordedAt: "2026-12-09T10:00:00.000Z",
        isSelection: true,
        suggestion: {
          id: "abfde575e849fb00",
          context: text,
          anchor: "de eso",
          suggestedText: "a eso",
          justification: "Régimen: «respuesta a».",
          category: "gramática",
          severity: "high",
          type: "track-change",
        },
        review: { kind: "resolution-requested", action: "reject", comment: "No <aplica> & punto" },
      },
    ],
  };
}

describe("ReviewLedgerXml", () => {
  it("writes one namespaced root element", () => {
    const xml = encodeReviewLedgerXml(snapshot("texto"));

    expect(xml.startsWith(`<reviewLedger xmlns="${REVIEW_LEDGER_XML_NAMESPACE}">`)).toBe(true);
    expect(xml.endsWith("</reviewLedger>")).toBe(true);
  });

  it("round-trips text that XML or CDATA would break", () => {
    const tricky = "la respuesta de eso —hizo— <b>\"x\"</b> & 'y' ]]> 😀\nfin";

    const xml = encodeReviewLedgerXml(snapshot(tricky));

    expect(decodeReviewLedgerXml(xml)).toEqual({ status: "loaded", snapshot: snapshot(tricky) });
  });

  it("reads the part back as Word returns it, with an XML declaration and numeric entities", () => {
    const xml = encodeReviewLedgerXml(snapshot("a < b"))
      .replace("&lt;", "&#60;")
      .replace("&amp;", "&#x26;");

    expect(decodeReviewLedgerXml(`<?xml version="1.0" standalone="no"?>\r\n${xml}`)).toEqual({
      status: "loaded",
      snapshot: snapshot("a < b"),
    });
  });

  it("never writes the noncharacters U+FFFE and U+FFFF, which XML forbids", () => {
    const text = "antes \ufffe medio \uffff fin";

    const xml = encodeReviewLedgerXml(snapshot(text));

    expect(xml).not.toMatch(/[\ufffe\uffff]/);
    expect(decodeReviewLedgerXml(xml)).toEqual({ status: "loaded", snapshot: snapshot(text) });
  });

  it("reports a ledger of another schema version as unsupported", () => {
    const xml = encodeReviewLedgerXml({ ...snapshot("x"), schemaVersion: 2 });

    expect(decodeReviewLedgerXml(xml)).toEqual({ status: "unsupported", schemaVersion: 2 });
  });

  it.each([
    ["no root element", "<other/>"],
    [
      "malformed JSON",
      `<reviewLedger xmlns="${REVIEW_LEDGER_XML_NAMESPACE}">{not json</reviewLedger>`,
    ],
    [
      "entries that are not ledger entries",
      `<reviewLedger xmlns="${REVIEW_LEDGER_XML_NAMESPACE}">{"schemaVersion":1,"entries":[{"x":1}]}</reviewLedger>`,
    ],
    [
      "a missing schema version",
      `<reviewLedger xmlns="${REVIEW_LEDGER_XML_NAMESPACE}">{"entries":[]}</reviewLedger>`,
    ],
  ])("reports %s as unreadable", (_case, xml) => {
    expect(decodeReviewLedgerXml(xml).status).toBe("unreadable");
  });
});
