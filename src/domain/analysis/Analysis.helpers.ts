import type { Suggestion } from "../suggestion/Suggestion.types";
import { ANALYSIS_PASSES } from "./Analysis.constants";
import type {
  AnalysisPass,
  AnalysisProgressView,
  AnalysisSnapshot,
  ChunkAnalysisResult,
} from "./Analysis.types";

/** Returns every suggestion of an analysis, in chunk order. */
export function collectAnalysisSuggestions(snapshot: AnalysisSnapshot): Suggestion[] {
  return sortByChunkIndex(snapshot.chunks).flatMap((chunk) => chunk.suggestions);
}

/**
 * Describes each failed chunk with the backend's real cause, prefixed with its
 * position when the analysis has more than one chunk.
 */
export function describeAnalysisFailures(snapshot: AnalysisSnapshot): string[] {
  const chunkCount = snapshot.chunks.length;

  return sortByChunkIndex(snapshot.chunks)
    .filter((chunk) => chunk.status === "failed")
    .map((chunk) => {
      const cause = chunk.error ?? "el backend no informó la causa";
      return chunkCount > 1 ? `Fragmento ${chunk.chunkIndex + 1}: ${cause}` : cause;
    });
}

/** Counts the chunks that reached a terminal status. */
export function countFinishedChunks(snapshot: AnalysisSnapshot): number {
  return snapshot.chunks.filter((chunk) => chunk.status !== "queued" && chunk.status !== "running")
    .length;
}

/** Counts the suggestions the backend discarded across every chunk. */
export function countDroppedSuggestions(snapshot: AnalysisSnapshot): number {
  return snapshot.chunks.reduce((total, chunk) => total + chunk.dropped, 0);
}

/** Explains why an analysis produced no suggestions. */
export function describeNoSuggestionsReason(failures: string[]): string {
  return failures.length > 0
    ? `El análisis falló: ${failures.join(" · ")}`
    : "No se encontraron sugerencias editoriales.";
}

/** Extracts what the taskpane shows of an analysis: its progress and profile status. */
export function toAnalysisProgressView(snapshot: AnalysisSnapshot): AnalysisProgressView {
  return { progress: snapshot.progress, profile: snapshot.profile };
}

/** Whether two views show the same pass, section and profile status. */
export function isSameAnalysisProgressView(
  left: AnalysisProgressView,
  right: AnalysisProgressView
): boolean {
  return (
    left.progress?.pass === right.progress?.pass &&
    left.progress?.section === right.progress?.section &&
    (left.progress === null) === (right.progress === null) &&
    left.profile === right.profile
  );
}

/** Returns a copy of the chunks ordered by chunk index. */
function sortByChunkIndex(chunks: ChunkAnalysisResult[]): ChunkAnalysisResult[] {
  return [...chunks].sort((a, b) => a.chunkIndex - b.chunkIndex);
}

/**
 * Whether the hub reported a pass this add-in knows. A newer hub may run a
 * pass an older add-in has never heard of.
 */
export function isAnalysisPass(pass: string): pass is AnalysisPass {
  return (ANALYSIS_PASSES as readonly string[]).includes(pass);
}
