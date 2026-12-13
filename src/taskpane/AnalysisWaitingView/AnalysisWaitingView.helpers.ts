import type { AnalysisProgress, AnalysisSection } from "../../domain/analysis/Analysis.types";
import { tallyMarkedCategories } from "../../domain/suggestion/SuggestionCategory.helpers";
import type { AnalysisWaitingState } from "../AnalysisWaitingState";
import {
  BEAT_PERIOD_MS,
  BEAT_SEQUENCE,
  BEAT_TIMES_MS,
  CORRECTION_COPY,
  FOCUS_LINES,
  FOCUS_ORDER,
  FOCUS_ROTATION_MS,
  INSTRUCTIONS_COPY,
  JOURNEY_NODES,
  LOCATING_COPY,
  MARKING_COPY,
  MARKING_HEADLINE,
  MARKING_STAGE_SCALE,
  NODE_SR_PREFIX,
  PAGE_MARKS,
  PREPARING_COPY,
  QUILL_REST,
  SECTION_PILLS,
  SECTION_SR_PREFIX,
  TOAST_VISIBLE_MS,
  TRACK_PERCENT_BY_NODE,
} from "./AnalysisWaitingView.constants";
import type {
  CategoryPillView,
  JourneyNodeStatus,
  JourneyNodeView,
  MarkingCardView,
  PageMarkView,
  QuillMotion,
  SectionPillView,
  StageToastView,
  StageView,
  WaitingView,
} from "./AnalysisWaitingView.types";

/** What the correction pass's illustrative layer shows at one moment. */
type IllustrativeLayer = Readonly<{
  focus: string | null;
  lit: string | null;
  seen: ReadonlySet<string>;
  beats: number;
  toast: StageToastView | null;
}>;

/** Display name of a category: the add-in's own name when it knows it, else what the hub sent. */
function categoryLabel(category: string): string {
  return tallyMarkedCategories([category])[0]?.label ?? category.trim();
}

/** Formats a duration in milliseconds as m:ss. */
function formatElapsed(durationMs: number): string {
  const seconds = Math.floor(Math.max(0, durationMs) / 1000);
  return `${Math.floor(seconds / 60)}:${String(seconds % 60).padStart(2, "0")}`;
}

/** Time of the n-th "+1" notice, counted from the start of the writing section. */
function beatTimeMs(index: number): number {
  const length = BEAT_TIMES_MS.length;
  return Math.floor(index / length) * BEAT_PERIOD_MS + BEAT_TIMES_MS[index % length];
}

/** How many "+1" notices the writing section has raised after the given time. */
function countBeats(elapsedMs: number): number {
  if (elapsedMs <= 0) {
    return 0;
  }
  const cycles = Math.floor(elapsedMs / BEAT_PERIOD_MS);
  const rest = elapsedMs - cycles * BEAT_PERIOD_MS;
  return cycles * BEAT_TIMES_MS.length + BEAT_TIMES_MS.filter((time) => time <= rest).length;
}

/** Index of the journey node the wait is on. */
function activeNodeIndex(state: AnalysisWaitingState): number {
  if (state.stage === "marking") {
    return 4;
  }
  if (state.stage === "locating") {
    return 3;
  }
  if (state.analysis === null) {
    return 0;
  }
  return state.analysis.progress?.pass === "instructions" ? 1 : 2;
}

/** Where journey node `index` stands when node `active` is the current one. */
function nodeStatus(index: number, active: number, sawInstructions: boolean): JourneyNodeStatus {
  if (index === active) {
    return "active";
  }
  if (index > active) {
    return "pending";
  }
  return index === 1 && !sawInstructions ? "skipped" : "done";
}

/** Builds the five journey nodes. */
function buildJourney(state: AnalysisWaitingState, active: number): JourneyNodeView[] {
  return JOURNEY_NODES.map((node, index) => {
    const status = nodeStatus(index, active, state.sawInstructions);
    return { ...node, status, srPrefix: NODE_SR_PREFIX[status] };
  });
}

/** Builds the Leyendo / Anotando / Repasando pills of the pass in progress. */
function buildSections(progress: AnalysisProgress | null): SectionPillView[] | null {
  if (progress === null) {
    return null;
  }
  const current = SECTION_PILLS.findIndex((pill) => pill.section === progress.section);
  return SECTION_PILLS.map((pill, index) => {
    const status = index < current ? "done" : index === current ? "active" : "pending";
    return { ...pill, status, srPrefix: SECTION_SR_PREFIX[status] };
  });
}

/** When the section started, falling back to now for a section the clock has not stamped yet. */
function sectionStart(
  state: AnalysisWaitingState,
  section: AnalysisSection,
  nowMs: number
): number {
  return state.sectionStartedAtMs[section] ?? nowMs;
}

/**
 * Derives the illustrative layer of the correction pass from the local clock.
 * It is not data: the categories rotate and the notices appear on a fixed,
 * uneven schedule, so the same moment always draws the same thing.
 */
function deriveIllustrativeLayer(
  state: AnalysisWaitingState,
  progress: AnalysisProgress | null,
  nowMs: number
): IllustrativeLayer {
  const none: IllustrativeLayer = {
    focus: null,
    lit: null,
    seen: new Set(),
    beats: 0,
    toast: null,
  };
  if (progress?.pass !== "correction") {
    return none;
  }

  if (progress.section === "reading") {
    const elapsed = Math.max(0, nowMs - sectionStart(state, "reading", nowMs));
    return {
      ...none,
      focus: FOCUS_ORDER[Math.floor(elapsed / FOCUS_ROTATION_MS) % FOCUS_ORDER.length],
    };
  }

  if (progress.section === "checking") {
    const writing = state.sectionStartedAtMs.writing;
    const checking = sectionStart(state, "checking", nowMs);
    return { ...none, beats: writing === undefined ? 0 : countBeats(checking - writing) };
  }

  const elapsed = nowMs - sectionStart(state, "writing", nowMs);
  const beats = countBeats(elapsed);
  const seen = new Set(BEAT_SEQUENCE.slice(0, Math.min(beats, BEAT_SEQUENCE.length)));
  if (beats === 0 || elapsed - beatTimeMs(beats - 1) >= TOAST_VISIBLE_MS) {
    return { ...none, seen, beats };
  }
  const lit = BEAT_SEQUENCE[(beats - 1) % BEAT_SEQUENCE.length];
  return {
    focus: null,
    lit,
    seen,
    beats,
    toast: { key: beats - 1, text: `+1 ${categoryLabel(lit)}` },
  };
}

/** Builds the category pills the illustrative layer lights up, or none outside reading and writing. */
function buildCategories(
  progress: AnalysisProgress | null,
  layer: IllustrativeLayer
): CategoryPillView[] | null {
  const showing =
    progress?.pass === "correction" &&
    (progress.section === "reading" || progress.section === "writing");
  if (!showing) {
    return null;
  }
  return FOCUS_ORDER.map((key) => ({
    key,
    label: categoryLabel(key),
    tone:
      key === layer.lit
        ? "lit"
        : key === layer.focus
          ? "focus"
          : layer.seen.has(key)
            ? "seen"
            : "idle",
  }));
}

/** Headline and detail of the analysing stage, from what the hub reported. */
function deriveAnalyzingCopy(
  state: AnalysisWaitingState,
  layer: IllustrativeLayer,
  pipelineMessage: string
): { headline: string; detail: string } {
  const progress = state.analysis?.progress ?? null;
  if (state.analysis === null) {
    return PREPARING_COPY;
  }
  if (progress === null) {
    return { headline: CORRECTION_COPY.headline, detail: pipelineMessage };
  }
  if (progress.pass === "instructions") {
    return {
      headline: INSTRUCTIONS_COPY.headline,
      detail: INSTRUCTIONS_COPY.detail[progress.section],
    };
  }
  return {
    headline: CORRECTION_COPY.headline,
    detail:
      progress.section === "reading" && layer.focus !== null
        ? FOCUS_LINES[layer.focus]
        : CORRECTION_COPY.detail[progress.section === "reading" ? "writing" : progress.section],
  };
}

/** What the quill does, from the stage and the section. */
function deriveMotion(state: AnalysisWaitingState, progress: AnalysisProgress | null): QuillMotion {
  if (state.stage === "marking") {
    return "marking";
  }
  return state.stage === "analyzing" && progress ? progress.section : "resting";
}

/** The lines of the page the sketch or the marked suggestions fall on. */
function buildMarks(
  state: AnalysisWaitingState,
  layer: IllustrativeLayer
): { marks: PageMarkView[]; marked: number; total: number } {
  const marked = state.marking?.markedCategories.length ?? 0;
  const total = state.marking?.current.total ?? 0;
  if (state.stage === "marking") {
    const lines = PAGE_MARKS.slice(0, Math.min(total, PAGE_MARKS.length));
    return {
      marks: lines.map((line, index) => ({
        ...line,
        tone: index < marked ? "marked" : "pending",
      })),
      marked,
      total,
    };
  }
  const tone = state.stage === "locating" ? "pending" : "sketch";
  const count =
    state.stage === "locating" ? PAGE_MARKS.length : Math.min(layer.beats, PAGE_MARKS.length);
  return { marks: PAGE_MARKS.slice(0, count).map((line) => ({ ...line, tone })), marked, total };
}

/** Builds the quill and page the stage draws. */
function buildStage(
  state: AnalysisWaitingState,
  progress: AnalysisProgress | null,
  layer: IllustrativeLayer
): StageView {
  const motion = deriveMotion(state, progress);
  const { marks, marked, total } = buildMarks(state, layer);
  const isMarking = state.stage === "marking";
  const line = PAGE_MARKS[Math.min(marked, Math.min(total, PAGE_MARKS.length) - 1)];
  return {
    motion,
    scale: isMarking ? MARKING_STAGE_SCALE : 1,
    ink: motion === "writing",
    band: motion === "reading",
    sweep: motion === "checking",
    marks,
    quill: isMarking && line ? { x: line.x + line.width / 2, y: line.y + 2 } : QUILL_REST,
    toast: layer.toast,
    badge: isMarking ? `${marked}/${total}` : null,
    profileNote:
      state.stage !== "analyzing" && state.analysis?.profile === "pending"
        ? MARKING_COPY.profile
        : null,
  };
}

/** Builds the card of the suggestion Word is marking, with the tally of the ones already marked. */
function buildCard(state: AnalysisWaitingState): {
  card: MarkingCardView | null;
  tally: string | null;
} {
  const marking = state.marking;
  if (state.stage !== "marking" || marking === null) {
    return { card: null, tally: null };
  }
  const { suggestion } = marking.current;
  const isComment = suggestion.type === "comment-only";
  const tally = tallyMarkedCategories(marking.markedCategories);
  return {
    card: {
      id: suggestion.id,
      category: categoryLabel(suggestion.category),
      kind: isComment ? MARKING_COPY.comment : MARKING_COPY.change,
      isComment,
      anchor: suggestion.anchor,
      suggestedText: isComment ? "" : (suggestion.suggestedText ?? ""),
      justification: suggestion.justification,
    },
    tally:
      tally.length === 0
        ? MARKING_COPY.tallyEmpty
        : MARKING_COPY.tallyPrefix +
          tally.map((entry) => `${entry.label} ${entry.count}`).join(" · "),
  };
}

/**
 * Derives everything the waiting screen draws from the events gathered so far
 * and the clock: journey, section pills, editor-voice lines, the illustrative
 * layer of the correction pass, the quill, and the card of the suggestion Word
 * is marking. Pure: the same state and time always give the same view.
 *
 * @param state - What the pipeline events reported for this wait.
 * @param nowMs - The wall clock, in milliseconds.
 * @param pipelineMessage - The pipeline's own message, shown when the hub reports no section.
 */
export function deriveWaitingView(
  state: AnalysisWaitingState,
  nowMs: number,
  pipelineMessage: string
): WaitingView {
  const progress = state.analysis?.progress ?? null;
  const active = activeNodeIndex(state);
  const layer = deriveIllustrativeLayer(state, progress, nowMs);
  const sections = state.stage === "analyzing" ? buildSections(progress) : null;
  const { card, tally } = buildCard(state);
  const marked = state.marking?.markedCategories.length ?? 0;

  let copy: { headline: string; detail: string };
  if (state.stage === "marking") {
    copy = {
      headline: MARKING_HEADLINE,
      detail: `${marked} de ${state.marking?.current.total ?? 0}`,
    };
  } else if (state.stage === "locating") {
    copy = LOCATING_COPY;
  } else {
    copy = deriveAnalyzingCopy(state, layer, pipelineMessage);
  }

  const activeSection = sections?.find((pill) => pill.status === "active");
  return {
    ...copy,
    announcement: [copy.headline, activeSection?.label].filter(Boolean).join(". "),
    elapsed: formatElapsed(nowMs - state.startedAtMs),
    journey: buildJourney(state, active),
    trackPercent: TRACK_PERCENT_BY_NODE[active],
    sections,
    categories: state.stage === "analyzing" ? buildCategories(progress, layer) : null,
    showInstructions: state.stage === "analyzing" && progress?.pass === "instructions",
    card,
    tally,
    stage: buildStage(state, progress, layer),
  };
}
