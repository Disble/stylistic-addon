import type { TextChunk } from "../chunking/TextChunk.types";
import type { ANALYSIS_PASSES } from "./Analysis.constants";
import type { AnalysisProfileId } from "../Profile.types";
import type { Suggestion } from "../suggestion/Suggestion.types";

/** Whether the analysis backend can analyze right now. */
export interface AnalysisReadiness {
  /** True when the backend is reachable and has a model to analyze with. */
  ready: boolean;

  /** User-facing reason shown when `ready` is false. */
  reason?: string;
}

/** Everything the backend needs to start analyzing one document. */
export interface AnalysisRequest {
  /** Stable document UUID persisted by the add-in in the Word document. */
  documentUuid: string;

  /** The document's name as the author sees it in Word, when it has one. */
  documentTitle?: string;

  /** Editorial genre the document is analyzed for. */
  genre: AnalysisProfileId;

  /** Text chunks to analyze, in document order. */
  chunks: TextChunk[];
}

/** Lifecycle of a whole analysis. Every status except `running` is terminal. */
export type AnalysisStatus = "running" | "completed" | "partial" | "failed" | "canceled";

/** Lifecycle of one chunk inside an analysis. */
export type ChunkAnalysisStatus = "queued" | "running" | "completed" | "failed" | "canceled";

/** Current outcome of one chunk inside an analysis. */
export interface ChunkAnalysisResult {
  /** Zero-based index of the chunk this result belongs to. */
  chunkIndex: number;

  /** Current lifecycle status of the chunk. */
  status: ChunkAnalysisStatus;

  /** Suggestions produced for the chunk; empty until it completes. */
  suggestions: Suggestion[];

  /** Suggestions the backend discarded because they broke the contract. */
  dropped: number;

  /** Real cause reported by the backend when the chunk failed. */
  error?: string;
}

/** Pass of the analysis the hub is working on. */
export type AnalysisPass = (typeof ANALYSIS_PASSES)[number];

/** What the hub is doing within a pass. */
export type AnalysisSection = "reading" | "writing" | "checking";

/** Where a running analysis is: the pass and the section within it. */
export interface AnalysisProgress {
  /**
   * `static-check` is the quick spelling and style checks, without AI;
   * `instructions` the preference-guided pass; `correction` the correct-text pass.
   */
  pass: AnalysisPass;

  /** What the hub is doing within the pass. */
  section: AnalysisSection;
}

/** Outcome of the background update of the author's profile. */
export type ProfileStatus = "pending" | "updated" | "unchanged" | "failed";

/** What the taskpane needs to show of an analysis while it is polled. */
export interface AnalysisProgressView {
  /** Where the analysis is; `null` when no part of it is running. */
  progress: AnalysisProgress | null;

  /** Status of the background profile update. */
  profile: ProfileStatus;
}

/** Point-in-time view of an analysis and each of its chunks. */
export interface AnalysisSnapshot {
  /** Backend-issued analysis identifier used to poll and cancel. */
  analysisId: string;

  /** Current lifecycle status of the whole analysis. */
  status: AnalysisStatus;

  /** Per-chunk outcomes, ordered by chunk index. */
  chunks: ChunkAnalysisResult[];

  /** Live progress; `null` when no part is running. */
  progress: AnalysisProgress | null;

  /** Status of the background profile update. */
  profile: ProfileStatus;
}

/** Analysis references the taskpane needs for cancel and retry-query actions. */
export interface AnalysisSessionSnapshot {
  /** Whether the originating analysis targeted the current selection. */
  isSelection: boolean;

  /** Analysis still being polled, which the user can cancel. */
  activeAnalysisId: string | null;

  /** Analysis whose polling failed locally and can be queried again. */
  retryableAnalysisId: string | null;
}
