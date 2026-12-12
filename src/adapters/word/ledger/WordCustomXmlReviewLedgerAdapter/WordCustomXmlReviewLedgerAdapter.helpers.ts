/* global Word */

import {
  REVIEW_LEDGER_SCHEMA_VERSION,
  mergeLedgerEntries,
} from "../../../../domain/review/ReviewLedger";
import type {
  LedgerEntry,
  ReviewLedgerLoadResult,
  ReviewLedgerSnapshot,
} from "../../../../domain/review/ReviewLedger";
import {
  REVIEW_LEDGER_XML_NAMESPACE,
  REVIEW_LEDGER_XML_ROOT,
  REVIEW_LEDGER_XML_ROOT_PATTERN,
  XML_ENTITY_PATTERN,
  XML_FORBIDDEN_JSON_CHARACTERS,
  XML_NAMED_ENTITIES,
} from "./WordCustomXmlReviewLedgerAdapter.constants";

/** Escapes text for an XML text node. */
function escapeXmlText(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/** Resolves the predefined and numeric XML entities of a text node. */
function unescapeXmlText(text: string): string {
  return text.replace(
    XML_ENTITY_PATTERN,
    (_match: string, hex: string | undefined, decimal: string | undefined, named: string) => {
      if (hex) {
        return String.fromCodePoint(Number.parseInt(hex, 16));
      }
      if (decimal) {
        return String.fromCodePoint(Number.parseInt(decimal, 10));
      }
      return XML_NAMED_ENTITIES[named];
    }
  );
}

/**
 * Serializes to JSON whose text XML 1.0 accepts: the noncharacters JSON leaves
 * literal (U+FFFE, U+FFFF) become `\\uXXXX` escapes, which JSON reads back as is.
 */
function toXmlSafeJson(snapshot: ReviewLedgerSnapshot): string {
  return JSON.stringify(snapshot).replace(
    XML_FORBIDDEN_JSON_CHARACTERS,
    (character) => `\\u${character.charCodeAt(0).toString(16)}`
  );
}

/** Serializes a ledger snapshot into the custom XML part's content. */
export function encodeReviewLedgerXml(snapshot: ReviewLedgerSnapshot): string {
  const root = REVIEW_LEDGER_XML_ROOT;
  return `<${root} xmlns="${REVIEW_LEDGER_XML_NAMESPACE}">${escapeXmlText(toXmlSafeJson(snapshot))}</${root}>`;
}

/** Whether a parsed value has the shape of a stored ledger entry. */
export function isLedgerEntry(value: unknown): value is LedgerEntry {
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const entry = value as Partial<LedgerEntry>;
  return (
    typeof entry.analysisId === "string" &&
    typeof entry.suggestion?.id === "string" &&
    typeof entry.suggestion?.context === "string" &&
    typeof entry.suggestion?.anchor === "string" &&
    typeof entry.review?.kind === "string"
  );
}

/** Reads the custom XML part's content back into a ledger snapshot. */
export function decodeReviewLedgerXml(xml: string): ReviewLedgerLoadResult {
  const match = REVIEW_LEDGER_XML_ROOT_PATTERN.exec(xml);
  if (!match) {
    return { status: "unreadable", reason: "missing reviewLedger root element" };
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(unescapeXmlText(match[1]));
  } catch (error) {
    return { status: "unreadable", reason: `invalid JSON: ${(error as Error).message}` };
  }
  const candidate = parsed as Partial<ReviewLedgerSnapshot> | null;
  if (typeof candidate?.schemaVersion !== "number") {
    return { status: "unreadable", reason: "missing schemaVersion" };
  }
  if (candidate.schemaVersion !== REVIEW_LEDGER_SCHEMA_VERSION) {
    return { status: "unsupported", schemaVersion: candidate.schemaVersion };
  }
  if (!Array.isArray(candidate.entries) || !candidate.entries.every(isLedgerEntry)) {
    return { status: "unreadable", reason: "entries are not ledger entries" };
  }
  return {
    status: "loaded",
    snapshot: { schemaVersion: candidate.schemaVersion, entries: candidate.entries },
  };
}

/**
 * Combines the decoded content of every ledger part. Any part this version cannot
 * use blocks the whole ledger, so a later save never deletes it unread.
 */
export function mergeReviewLedgerLoads(
  results: readonly ReviewLedgerLoadResult[]
): ReviewLedgerLoadResult {
  const snapshots: ReviewLedgerSnapshot[] = [];
  for (const result of results) {
    if (result.status !== "loaded") {
      return result;
    }
    snapshots.push(result.snapshot);
  }
  return {
    status: "loaded",
    snapshot: {
      schemaVersion: REVIEW_LEDGER_SCHEMA_VERSION,
      entries: mergeLedgerEntries(snapshots.map((snapshot) => snapshot.entries)),
    },
  };
}

/**
 * Loads the ids of the custom XML parts that hold the review ledger and syncs once.
 *
 * @param context - The request context of the surrounding `Word.run`.
 * @returns The ledger parts, ready to read or modify.
 */
export async function loadLedgerParts(
  context: Word.RequestContext
): Promise<Word.CustomXmlPartScopedCollection> {
  const parts = context.document.customXmlParts.getByNamespace(REVIEW_LEDGER_XML_NAMESPACE);
  parts.load("items/id");
  await context.sync();
  return parts;
}
