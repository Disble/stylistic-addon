/**
 * Addresses the analyses a Stylistic Hub has stored, without Word.
 *
 * The hub keeps, for every analysis, the exact text the add-in sent and every
 * suggestion that came back. This script reads a COPY of those databases,
 * rebuilds the paragraphs of each analysed text and counts what the add-in's
 * own `addressSuggestions` does with each suggestion.
 *
 * It needs no Word and no model, and it prints counts only, never document text.
 *
 * Usage:
 *   bun scripts/measure/addressingCorpus.mjs <dir>
 *   bun scripts/measure/addressingCorpus.mjs <dir> --export <corpus.json>
 *
 * `--export` writes the corpus (analysed text and suggestions) for the lab's
 * replay probe instead of measuring. That file holds real document text: keep
 * it out of the repository.
 *
 * `<dir>` holds copies of the hub's `stylistic.db` and `workflows.db` (with
 * their `-wal` and `-shm` files). Copy them first; do not point it at the live
 * files of a running hub.
 */

import { Database } from "bun:sqlite";
import { writeFileSync } from "node:fs";
import path from "node:path";
import { addressSuggestions } from "../../src/domain/addressing/addressSuggestions.ts";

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

/**
 * The paragraphs an analysed text came from. Its tabs stay in the paragraph
 * text, so the text derived from this snapshot is the analysed text itself.
 */
function toSnapshot(text) {
  return {
    paragraphs: text.split("\n\n").map((paragraph, index) => ({
      key: `p${index}`,
      text: paragraph,
      indented: false,
      pendingChanges: false,
    })),
  };
}

function printTally(title, keys) {
  const counts = new Map();
  for (const key of keys) {
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }
  console.log(`\n${title} (n=${keys.length})`);
  for (const [key, count] of [...counts.entries()].sort((left, right) => right[1] - left[1])) {
    const share = ((100 * count) / keys.length).toFixed(1);
    console.log(`  ${String(count).padStart(5)}  ${share.padStart(5)}%  ${key}`);
  }
}

function main() {
  const [directory, option, exportPath] = process.argv.slice(2);
  if (!directory) {
    console.error("Usage: bun scripts/measure/addressingCorpus.mjs <dir> [--export <corpus.json>]");
    process.exit(1);
  }

  const corpus = loadCorpus(directory);
  if (option === "--export") {
    writeFileSync(exportPath, JSON.stringify(corpus), "utf8");
    console.log(`Exported ${corpus.length} analysed chunks to ${exportPath}`);
    return;
  }

  const outcomes = [];
  for (const analysis of corpus) {
    const { addressed, failures } = addressSuggestions(
      toSnapshot(analysis.text),
      analysis.suggestions
    );
    outcomes.push(
      ...addressed.map(() => "addressed"),
      ...failures.map((failure) =>
        failure.locateFailure
          ? `${failure.reason} (${failure.locateFailure.stage})`
          : failure.reason
      )
    );
  }

  console.log(`Corpus: ${corpus.length} analysed chunks, ${outcomes.length} suggestions.`);
  printTally("Addressing outcome", outcomes);
}

main();
