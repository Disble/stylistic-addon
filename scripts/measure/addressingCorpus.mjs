/**
 * Measures how the analyses a Stylistic Hub has stored would be addressed.
 *
 * The hub keeps, for every analysis, the exact text the add-in sent and every
 * suggestion that came back. This script reads a COPY of those databases and
 * counts, with the add-in's own matching code, how often each compensation of
 * `odd/tasks/suggestion-addressing.md` (Inventory) has something to do.
 *
 * It needs no Word and no model, and it prints counts only, never document text.
 *
 * Usage:
 *   bun scripts/measure/addressingCorpus.mjs <dir> [addin-apply-failures.log]
 *   bun scripts/measure/addressingCorpus.mjs <dir> --export <corpus.json>
 *   bun scripts/measure/addressingCorpus.mjs <dir> --facts <facts.json>
 *
 * `--export` writes the corpus (analysed text and suggestions) for the lab's
 * replay probe instead of measuring. That file holds real document text: keep
 * it out of the repository. `--facts` writes, per suggestion id, how the corpus
 * classifies it (no text), to join with a replay log.
 *
 * `<dir>` holds copies of the hub's `stylistic.db` and `workflows.db` (with
 * their `-wal` and `-shm` files). Copy them first; do not point it at the live
 * files of a running hub.
 */

import { Database } from "bun:sqlite";
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import {
  findUniqueLocatorSubstring,
  removeWhitespaceWithIndices,
} from "../../src/core/text-search/TextSearchCore.ts";
import { DEFAULT_WORD_SEARCH_MAX_LENGTH } from "../../src/core/text-search/TextSearchCore.constants.ts";
import { sortByContextPosition } from "../../src/adapters/word/BatchApplyOrchestrator.helpers.ts";
import { DeduplicateHandler } from "../../src/domain/pipeline/handlers/DeduplicateHandler.ts";

const DIAGNOSTIC_MESSAGE_PREFIX = "[diag-sync]";

// ---------------------------------------------------------------------------
// Corpus
// ---------------------------------------------------------------------------

/** Reads every stored analysis: the chunks it sent and the suggestions it kept. */
function loadCorpus(directory) {
  const workflows = new Database(path.join(directory, "workflows.db"), { readonly: true });
  const hub = new Database(path.join(directory, "stylistic.db"), { readonly: true });

  const chunkTexts = new Map();
  for (const row of workflows
    .query("select input from workflow_runs where workflow_name = 'analysis'")
    .all()) {
    const input = JSON.parse(row.input);
    for (const chunk of input.chunks) {
      chunkTexts.set(`${input.analysisId}/${chunk.id}`, chunk.parts.join(""));
    }
  }

  const analyses = new Map();
  for (const row of hub
    .query(
      `select s.id, s.analysis_id, s.chunk_id, s.body, a.document_key, a.created_at
         from suggestion s join analysis a on a.id = s.analysis_id
        order by a.created_at, s.chunk_id, s.part, s.position`
    )
    .all()) {
    const text = chunkTexts.get(`${row.analysis_id}/${row.chunk_id}`);
    if (text === undefined) continue;

    const key = `${row.analysis_id}/${row.chunk_id}`;
    if (!analyses.has(key)) {
      analyses.set(key, {
        analysisId: row.analysis_id,
        documentKey: row.document_key,
        createdAt: row.created_at,
        text,
        suggestions: [],
      });
    }
    analyses.get(key).suggestions.push({ id: row.id, ...JSON.parse(row.body) });
  }

  return [...analyses.values()];
}

/** Reads the apply failures the add-in reported, without diagnostic-beta timing lines. */
function loadFailures(logPath) {
  if (!logPath) return new Map();

  const failures = new Map();
  for (const line of readFileSync(logPath, "utf8").split("\n")) {
    if (!line.trim()) continue;
    const entry = JSON.parse(line);
    if (String(entry.message ?? "").startsWith(DIAGNOSTIC_MESSAGE_PREFIX)) continue;
    failures.set(entry.suggestionId, entry);
  }
  return failures;
}

// ---------------------------------------------------------------------------
// Matching
// ---------------------------------------------------------------------------

/** Start offsets of every occurrence of `needle` in `haystack`. */
function occurrences(needle, haystack) {
  const starts = [];
  if (needle.length === 0) return starts;
  let index = haystack.indexOf(needle);
  while (index >= 0) {
    starts.push(index);
    index = haystack.indexOf(needle, index + 1);
  }
  return starts;
}

/** Removes whitespace only, keeping the original index of each kept character. */
function withoutWhitespace(text) {
  const indices = [];
  let stripped = "";
  for (let index = 0; index < text.length; index += 1) {
    if (/\s/.test(text[index])) continue;
    stripped += text[index];
    indices.push(index);
  }
  return { text: stripped, indices };
}

/**
 * Finds `needle` in `haystack` with the weakest comparison that matches:
 * exact, then ignoring whitespace, then the add-in's normalization (quotes,
 * diacritics, field codes). Returns every match as a span of `haystack`.
 */
function locate(needle, haystack) {
  const exact = occurrences(needle, haystack);
  if (exact.length > 0) {
    return { tier: "exact", spans: exact.map((start) => [start, start + needle.length]) };
  }

  for (const [tier, strip] of [
    ["whitespace", withoutWhitespace],
    ["normalized", removeWhitespaceWithIndices],
  ]) {
    const strippedNeedle = strip(needle).text;
    const strippedHaystack = strip(haystack);
    const starts = occurrences(strippedNeedle, strippedHaystack.text);
    if (starts.length > 0) {
      return {
        tier,
        spans: starts.map((start) => [
          strippedHaystack.indices[start],
          strippedHaystack.indices[start + strippedNeedle.length - 1] + 1,
        ]),
      };
    }
  }

  return { tier: "none", spans: [] };
}

/** The paragraph of `text` that holds `offset`, as a span. */
function paragraphAt(text, offset) {
  const start = text.lastIndexOf("\n", offset - 1) + 1;
  const end = text.indexOf("\n", offset);
  return [start, end < 0 ? text.length : end];
}

const intersects = (left, right) => left[0] < right[1] && right[0] < left[1];
const contains = (outer, inner) => outer[0] <= inner[0] && inner[1] <= outer[1];

// ---------------------------------------------------------------------------
// Per-suggestion facts
// ---------------------------------------------------------------------------

/** Everything the script knows about one suggestion against the text it came from. */
function describeSuggestion(suggestion, text) {
  const context = locate(suggestion.context, text);
  const anchorInContext = occurrences(suggestion.anchor, suggestion.context).length;
  const facts = {
    id: suggestion.id,
    type: suggestion.type,
    contextLength: suggestion.context.length,
    anchorLength: suggestion.anchor.length,
    anchorIsContext: suggestion.anchor === suggestion.context,
    contextTier: context.tier,
    contextMatches: context.spans.length,
    anchorInContext,
    contextCrossesParagraph: false,
    anchorCrossesParagraph: false,
    anchorInParagraph: 0,
    prefixLocator: "not-needed",
    firstMatchInParagraphIsTarget: true,
    contextSpan: undefined,
    anchorSpan: undefined,
  };

  if (context.spans.length !== 1) return facts;

  const [contextStart, contextEnd] = context.spans[0];
  const slice = text.slice(contextStart, contextEnd);
  facts.contextSpan = context.spans[0];
  facts.contextCrossesParagraph = slice.includes("\n");

  const anchor = locate(suggestion.anchor, slice);
  if (anchor.spans.length === 1) {
    facts.anchorSpan = [contextStart + anchor.spans[0][0], contextStart + anchor.spans[0][1]];
    facts.anchorCrossesParagraph = text.slice(...facts.anchorSpan).includes("\n");
  }

  const paragraph = paragraphAt(text, contextStart);
  const paragraphText = text.slice(paragraph[0], paragraph[1]);
  const inParagraph = occurrences(suggestion.anchor, paragraphText);
  facts.anchorInParagraph = inParagraph.length;

  if (slice.length > DEFAULT_WORD_SEARCH_MAX_LENGTH) {
    const prefix = findUniqueLocatorSubstring(slice, text);
    if (prefix === null) {
      facts.prefixLocator = "none-unique";
    } else if (prefix.includes(suggestion.anchor)) {
      facts.prefixLocator = "holds-anchor";
    } else {
      facts.prefixLocator = "misses-anchor";
      facts.firstMatchInParagraphIsTarget =
        facts.anchorSpan !== undefined && paragraph[0] + inParagraph[0] === facts.anchorSpan[0];
    }
  }

  return facts;
}

/** The single outcome a pure addressing step would give this suggestion. */
function addressOutcome(facts) {
  if (facts.contextMatches === 0) return "context-not-in-text";
  if (facts.contextMatches > 1) return "context-repeats";
  if (facts.anchorInContext > 1) return "anchor-repeats-in-context";
  if (facts.anchorSpan === undefined) return "anchor-not-in-context";
  if (facts.anchorCrossesParagraph) return "anchor-crosses-paragraph";
  return "addressed";
}

// ---------------------------------------------------------------------------
// Per-batch facts
// ---------------------------------------------------------------------------

/**
 * How each addressed suggestion of one batch is touched by the others.
 *
 * `appliedBefore` uses the add-in's real ordering. A suggestion is exposed to
 * drift when an earlier-applied anchor lies in its context: `inside` is the one
 * shape the context rebase handles (single-paragraph context, anchor fully
 * inside it and away from the pending anchor); the other kinds fail closed.
 */
function describeBatch(analysis, factsById) {
  const order = sortByContextPosition(analysis.suggestions, analysis.text).map((s) => s.id);
  const positionInOrder = new Map(order.map((id, index) => [id, index]));
  const addressed = analysis.suggestions
    .map((suggestion) => factsById.get(suggestion.id))
    .filter((facts) => facts.anchorSpan !== undefined);

  const batch = new Map();
  for (const pending of addressed) {
    const others = addressed.filter((other) => other.id !== pending.id);
    const appliedBefore = others.filter(
      (other) => positionInOrder.get(other.id) < positionInOrder.get(pending.id)
    );
    const kinds = appliedBefore
      .filter((other) => intersects(other.anchorSpan, pending.contextSpan))
      .map((other) => driftKind(other, pending));

    batch.set(pending.id, {
      drift: kinds.find((kind) => kind !== "inside") ?? kinds[0] ?? "none",
      anchorOverlap: others.some((other) => intersects(other.anchorSpan, pending.anchorSpan)),
    });
  }
  return batch;
}

/** What an earlier-applied anchor inside a pending context does to that context. */
function driftKind(applied, pending) {
  if (intersects(applied.anchorSpan, pending.anchorSpan)) return "overlaps-anchor";
  if (!contains(pending.contextSpan, applied.anchorSpan)) return "straddles-context";
  if (pending.contextCrossesParagraph) return "context-crosses-paragraph";
  return "inside";
}

/** Suggestions the add-in's own deduplication would drop from this batch. */
async function countDeduplicated(analysis) {
  const context = { rawSuggestions: analysis.suggestions };
  const log = console.log;
  console.log = () => {};
  try {
    await new DeduplicateHandler().handle(context, async () => {});
  } finally {
    console.log = log;
  }
  return analysis.suggestions.length - context.uniqueSuggestions.length;
}

// ---------------------------------------------------------------------------
// Report
// ---------------------------------------------------------------------------

function tally(items, keyOf) {
  const counts = new Map();
  for (const item of items) {
    const key = String(keyOf(item));
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }
  return [...counts.entries()].sort((left, right) => right[1] - left[1]);
}

function printTally(title, items, keyOf) {
  console.log(`\n${title} (n=${items.length})`);
  for (const [key, count] of tally(items, keyOf)) {
    const share = items.length === 0 ? 0 : (100 * count) / items.length;
    console.log(`  ${String(count).padStart(5)}  ${share.toFixed(1).padStart(5)}%  ${key}`);
  }
}

async function main() {
  const [directory, logPath] = process.argv.slice(2);
  if (!directory) {
    console.error("Usage: bun scripts/measure/addressingCorpus.mjs <dir> [failures.log]");
    process.exit(1);
  }

  const corpus = loadCorpus(directory);
  if (logPath === "--export") {
    writeFileSync(process.argv[4], JSON.stringify(corpus), "utf8");
    console.log(`Exported ${corpus.length} analysed chunks to ${process.argv[4]}`);
    return;
  }

  const failures = loadFailures(logPath === "--facts" ? undefined : logPath);
  const all = [];
  let deduplicated = 0;

  for (const analysis of corpus) {
    const factsById = new Map(
      analysis.suggestions.map((s) => [s.id, describeSuggestion(s, analysis.text)])
    );
    const batch = describeBatch(analysis, factsById);
    deduplicated += await countDeduplicated(analysis);

    for (const facts of factsById.values()) {
      all.push({
        createdAt: analysis.createdAt,
        ...facts,
        ...(batch.get(facts.id) ?? { drift: "not-addressed", anchorOverlap: false }),
        outcome: addressOutcome(facts),
        failure: failures.get(facts.id),
      });
    }
  }

  if (logPath === "--facts") {
    const facts = all.map(({ id, drift, outcome, anchorOverlap }) => ({
      id,
      drift,
      outcome,
      anchorOverlap,
    }));
    writeFileSync(process.argv[4], JSON.stringify(facts), "utf8");
    console.log(`Wrote the facts of ${facts.length} suggestions to ${process.argv[4]}`);
    return;
  }

  const limit = DEFAULT_WORD_SEARCH_MAX_LENGTH;
  console.log(`Corpus: ${corpus.length} analysed chunks, ${all.length} suggestions.`);
  console.log(
    `Sizes: ${corpus.map((analysis) => analysis.suggestions.length).join(", ")} suggestions per chunk.`
  );

  printTally("Type", all, (s) => s.type);
  printTally(`Context longer than ${limit} characters`, all, (s) => s.contextLength > limit);
  printTally(`Anchor longer than ${limit} characters`, all, (s) => s.anchorLength > limit);
  printTally("Anchor is the whole context", all, (s) => s.anchorIsContext);
  printTally("Context found in the sent text by", all, (s) => s.contextTier);
  printTally("Times the context occurs in the sent text", all, (s) => s.contextMatches);
  printTally("Times the anchor occurs in its context", all, (s) => s.anchorInContext);
  printTally("Context crosses a paragraph break", all, (s) => s.contextCrossesParagraph);
  printTally(
    "Times the anchor occurs in the context's paragraph",
    all.filter((s) => s.contextSpan && !s.contextCrossesParagraph),
    (s) => Math.min(s.anchorInParagraph, 3) + (s.anchorInParagraph >= 3 ? "+" : "")
  );

  const long = all.filter((s) => s.contextSpan && s.contextLength > limit);
  printTally("Long contexts: what the unique prefix gives", long, (s) => s.prefixLocator);
  printTally(
    "Long contexts whose prefix misses the anchor: first match in the paragraph is the target",
    long.filter((s) => s.prefixLocator === "misses-anchor"),
    (s) => s.firstMatchInParagraphIsTarget
  );

  printTally("Pure addressing outcome", all, (s) => s.outcome);
  printTally("Drift exposure under today's apply order", all, (s) => s.drift);
  printTally("Anchor overlaps another suggestion's anchor", all, (s) => s.anchorOverlap);
  console.log(`\nDropped by deduplication: ${deduplicated} of ${all.length}`);

  const failed = all.filter((s) => s.failure);
  console.log(`\nReported apply failures matched to the corpus: ${failed.length}`);

  // Failures are only reported by recent add-in versions, so rates use the
  // analyses from the first one with a reported failure onward.
  const reportingSince = failed.map((s) => s.createdAt).sort()[0];
  const reporting = all.filter(
    (s) => reportingSince !== undefined && s.createdAt >= reportingSince
  );
  printTally(
    "Since failures are reported: drift exposure and whether the apply failed",
    reporting,
    (s) => `${s.drift} -> ${s.failure ? "failed" : "applied"}`
  );
  printTally("Failures by message", failed, (s) => s.failure.message);
  printTally("Failures by add-in version", failed, (s) => s.failure.addinVersion);
  printTally(
    "Failures by cause visible in the corpus",
    failed,
    (s) =>
      [
        s.anchorLength > limit ? "anchor>256" : "",
        s.contextCrossesParagraph ? "context-crosses-paragraph" : "",
        s.drift !== "none" ? `drift:${s.drift}` : "",
        s.outcome !== "addressed" ? `address:${s.outcome}` : "",
      ]
        .filter(Boolean)
        .join(" + ") || "none-visible"
  );
}

await main();
