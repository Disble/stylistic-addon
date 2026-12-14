import type { AnalysisPass, AnalysisSection } from "../../domain/analysis/Analysis.types";
import type { JourneyNodeView } from "./AnalysisWaitingView.types";

/** The journey nodes, in order. */
export const JOURNEY_NODES: ReadonlyArray<Pick<JourneyNodeView, "id" | "label">> = [
  { id: "text", label: "Texto" },
  { id: "checks", label: "Revisión" },
  { id: "instructions", label: "Instrucciones" },
  { id: "correction", label: "Corrección" },
  { id: "location", label: "Ubicación" },
  { id: "marking", label: "Marcado" },
];

/** The journey node each pass of the hub sits on. */
export const NODE_BY_PASS: Readonly<Record<AnalysisPass, JourneyNodeView["id"]>> = {
  "static-check": "checks",
  instructions: "instructions",
  correction: "correction",
};

/** The section pills, in the order the hub works through them. */
export const SECTION_PILLS: ReadonlyArray<{ section: AnalysisSection; label: string }> = [
  { section: "reading", label: "Leyendo" },
  { section: "writing", label: "Anotando" },
  { section: "checking", label: "Repasando" },
];

/** What a screen reader hears before each journey node status. */
export const NODE_SR_PREFIX = {
  done: "Completado: ",
  active: "En curso: ",
  pending: "Pendiente: ",
  skipped: "Omitido: ",
} as const;

/** What a screen reader hears before each section pill status. */
export const SECTION_SR_PREFIX = {
  done: "Hecho: ",
  active: "Ahora: ",
  pending: "Después: ",
} as const;

/** Headline and detail while the hub has no part running: before its first answer, or between parts. */
export const PREPARING_COPY = {
  headline: "Preparando tu texto",
  detail: "Abriendo el manuscrito en Stylistic Hub…",
} as const;

/** Headline and detail of the quick checks; they run without sections. */
export const STATIC_CHECK_COPY = {
  headline: "Revisión rápida",
  detail: "Ortografía, frases gastadas y hábitos de estilo. Sin IA.",
} as const;

/** Headline of the instructions pass, and what it says in each section. */
export const INSTRUCTIONS_COPY = {
  headline: "Aplicando tus instrucciones",
  detail: {
    reading: "Leyendo tus instrucciones con calma…",
    writing: "Tomando nota de cómo quieres tu texto…",
    checking: "Asegurándonos de no olvidar ninguna…",
  },
} as const;

/** Headline of the correction pass, and what it says in the sections without a rotating line. */
export const CORRECTION_COPY = {
  headline: "Corrigiendo tu estilo",
  detail: {
    writing: "Anotando sugerencias al margen…",
    checking: "Una última lectura antes de entregártelas…",
  },
} as const;

/** Copy of the steps after the hub finished. */
export const LOCATING_COPY = {
  headline: "Sugerencias validadas",
  detail: "Ubicándolas en tu documento.",
} as const;

/** What the waiting screen says about the work a cancel would lose, before and while Word marks. */
export const CANCEL_HINTS = {
  beforeMarking: {
    ask: null,
    confirm: "Se pierde lo que ya llevamos corregido.",
  },
  marking: {
    ask: "Si cancelas ahora, se conservan los cambios ya marcados.",
    confirm: "Se conservan los cambios ya marcados.",
  },
} as const;

/** Headline while Word marks the suggestions. */
export const MARKING_HEADLINE = "Marcando cambios en Word";

/** Editor-voice line shown while the correction pass reads, one per category in focus. */
export const FOCUS_LINES: Readonly<Record<string, string>> = {
  ortografia: "Repasando la ortografía con lupa…",
  puntuacion: "Revisando cada coma y cada raya…",
  lexico: "Buscando la palabra justa…",
  gramatica: "Comprobando que cada frase concuerde…",
  tipografia: "Mirando comillas, rayas y espacios…",
  estilo: "Afinando el ritmo de tus frases…",
};

/** Category keys in the order the reading rotation visits them. */
export const FOCUS_ORDER: readonly string[] = [
  "estilo",
  "puntuacion",
  "lexico",
  "gramatica",
  "tipografia",
  "ortografia",
];

/** How long the reading rotation stays on one category. */
export const FOCUS_ROTATION_MS = 2600;

/** Categories of the "+1" notices, in the order they appear; the sequence repeats. */
export const BEAT_SEQUENCE: readonly string[] = [
  "ortografia",
  "puntuacion",
  "estilo",
  "lexico",
  "gramatica",
  "puntuacion",
  "estilo",
  "tipografia",
  "lexico",
  "ortografia",
  "estilo",
  "puntuacion",
  "gramatica",
  "lexico",
  "estilo",
  "tipografia",
  "puntuacion",
  "ortografia",
  "estilo",
  "lexico",
];

/** Milliseconds from the previous notice to each notice of the sequence: uneven, but fixed. */
const BEAT_GAPS_MS: readonly number[] = BEAT_SEQUENCE.map(
  (_category, index) => 1400 + ((index * 37) % 11) * 250
);

/** Milliseconds a "+1" notice stays on screen. */
export const TOAST_VISIBLE_MS = 1800;

/** Where the quill rests, to the right of the page. */
export const QUILL_REST = { x: 238, y: 168 } as const;

/** Scale of the stage while Word marks, to leave room for the card. */
export const MARKING_STAGE_SCALE = 0.7;

/** Lines of the page the sketch marks and the marked suggestions fall on. */
export const PAGE_MARKS: ReadonlyArray<{ x: number; y: number; width: number }> = [
  80, 98, 116, 134,
].flatMap((y) => [0, 1, 2, 3, 4].map((column) => ({ x: 128 + column * 13, y, width: 9 })));

/** Copy of the marking card and the tally under it. */
export const MARKING_COPY = {
  change: "Cambio con control de cambios",
  comment: "Comentario al margen",
  tallyEmpty: "Llevando cada sugerencia a su lugar…",
  tallyPrefix: "En tu documento: ",
  profile: "Aprendiendo tu estilo",
} as const;

/** Milliseconds from the start of the writing section to each "+1" notice, repeating every period. */
export const BEAT_TIMES_MS: readonly number[] = BEAT_GAPS_MS.reduce<number[]>(
  (times, gap) => [...times, (times[times.length - 1] ?? 0) + gap],
  []
);

/** Milliseconds one full pass of the notice sequence takes. */
export const BEAT_PERIOD_MS: number = BEAT_TIMES_MS[BEAT_TIMES_MS.length - 1];
