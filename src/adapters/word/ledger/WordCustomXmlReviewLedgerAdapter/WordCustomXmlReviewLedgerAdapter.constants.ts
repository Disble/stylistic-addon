/** Namespace of the custom XML part that stores the review ledger in the document. */
export const REVIEW_LEDGER_XML_NAMESPACE = "urn:stylistic:review-ledger:v1";

/** Root element of the review ledger part; its text is the ledger as JSON. */
export const REVIEW_LEDGER_XML_ROOT = "reviewLedger";

/** Matches the ledger root element and captures its text content. */
export const REVIEW_LEDGER_XML_ROOT_PATTERN = /<reviewLedger\b[^>]*>([\s\S]*)<\/reviewLedger>/;

/** Matches the XML entities a host may write in place of literal characters. */
export const XML_ENTITY_PATTERN = /&(?:#x([0-9a-fA-F]+)|#(\d+)|(amp|lt|gt|quot|apos));/g;

/** Characters the five predefined XML entities stand for. */
export const XML_NAMED_ENTITIES: Readonly<Record<string, string>> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

/** Matches the noncharacters JSON leaves literal but XML 1.0 forbids in a text node. */
export const XML_FORBIDDEN_JSON_CHARACTERS = /[\uFFFE\uFFFF]/g;
