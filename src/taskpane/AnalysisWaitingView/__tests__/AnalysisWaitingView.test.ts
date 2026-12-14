import { describe, expect, it } from "vitest";
import type {
  AnalysisPass,
  AnalysisProgressView,
  AnalysisSection,
} from "../../../domain/analysis/Analysis.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import {
  beginAnalysisWaiting,
  enterAnalysisLocating,
  recordAnalysisView,
  recordDocumentTitle,
  recordSuggestionMarking,
} from "../../AnalysisWaitingState";
import type { AnalysisWaitingState } from "../../AnalysisWaitingState";
import { deriveWaitingView } from "../AnalysisWaitingView.helpers";

/** Builds a waiting state that went through the given hub views, each reported at its time. */
function stateAfter(...views: Array<[AnalysisProgressView, number]>): AnalysisWaitingState {
  return views.reduce(
    (state, [view, at]) => recordAnalysisView(state, view, at),
    beginAnalysisWaiting()
  );
}

/** Builds a view reporting the given pass and section. */
function at(pass: AnalysisPass, section: AnalysisSection) {
  return { progress: { pass, section }, profile: "unchanged" } satisfies AnalysisProgressView;
}

/** Builds a suggestion for the marking events. */
function suggestion(overrides: Partial<Suggestion> = {}): Suggestion {
  return {
    id: "s1",
    context: "ctx",
    anchor: "empezó a caminar lentamente",
    suggestedText: "caminó despacio",
    justification: "Más directo.",
    category: "estilo",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/** Builds the state of a wait whose marking reached the given suggestion. */
function marking(
  current: Suggestion,
  position: number,
  total: number,
  before: Suggestion[] = []
): AnalysisWaitingState {
  let state = enterAnalysisLocating(beginAnalysisWaiting());
  for (const [index, done] of before.entries()) {
    state = recordSuggestionMarking(state, { suggestion: done, position: index + 1, total });
  }
  return recordSuggestionMarking(state, { suggestion: current, position, total });
}

/** Lists the status of each journey node, in order. */
function statuses(state: AnalysisWaitingState, nowMs = 0): string[] {
  return deriveWaitingView(state, nowMs).journey.map((node) => node.status);
}

describe("deriveWaitingView journey", () => {
  it("names the six nodes in order", () => {
    const view = deriveWaitingView(beginAnalysisWaiting(), 0);

    expect(view.journey.map((node) => node.label)).toEqual([
      "Texto",
      "Revisión",
      "Instrucciones",
      "Corrección",
      "Ubicación",
      "Marcado",
    ]);
  });

  it("sits on Texto until the hub reports", () => {
    expect(statuses(beginAnalysisWaiting())).toEqual([
      "active",
      "pending",
      "pending",
      "pending",
      "pending",
      "pending",
    ]);
  });

  it("sits on Revisión during the quick checks", () => {
    const state = stateAfter([at("static-check", "checking"), 100]);

    expect(statuses(state)).toEqual(["done", "active", "pending", "pending", "pending", "pending"]);
  });

  it("sits on Instrucciones during the instructions pass", () => {
    const state = stateAfter(
      [at("static-check", "checking"), 50],
      [at("instructions", "reading"), 100]
    );

    expect(statuses(state)).toEqual(["done", "done", "active", "pending", "pending", "pending"]);
  });

  it("sits on Corrección during the correction pass, with Instrucciones done after it ran", () => {
    const state = stateAfter(
      [at("instructions", "checking"), 100],
      [at("correction", "reading"), 200]
    );

    expect(statuses(state)).toEqual(["done", "done", "done", "active", "pending", "pending"]);
  });

  it("goes straight to Corrección when the hub never reports instructions", () => {
    const state = stateAfter([at("correction", "reading"), 100]);

    expect(statuses(state)).toEqual(["done", "done", "skipped", "active", "pending", "pending"]);
  });

  it("sits on Ubicación once Word starts applying, and on Marcado with the first suggestion", () => {
    const locating = enterAnalysisLocating(stateAfter([at("correction", "checking"), 1]));

    expect(statuses(locating)).toEqual(["done", "done", "skipped", "done", "active", "pending"]);
    expect(statuses(marking(suggestion(), 1, 4))).toEqual([
      "done",
      "done",
      "skipped",
      "done",
      "done",
      "active",
    ]);
  });

  it("fills the track up to the active node", () => {
    const pct = (state: AnalysisWaitingState) => deriveWaitingView(state, 0).trackPercent;

    expect(pct(beginAnalysisWaiting())).toBe(0);
    expect(pct(stateAfter([at("static-check", "checking"), 1]))).toBe(20);
    expect(pct(stateAfter([at("instructions", "reading"), 1]))).toBe(40);
    expect(pct(stateAfter([at("correction", "reading"), 1]))).toBe(60);
    expect(pct(enterAnalysisLocating(beginAnalysisWaiting()))).toBe(80);
    expect(pct(marking(suggestion(), 1, 1))).toBe(100);
  });

  it("tells a screen reader what each node is doing", () => {
    const view = deriveWaitingView(stateAfter([at("correction", "reading"), 1]), 0);

    expect(view.journey.map((node) => node.srPrefix)).toEqual([
      "Completado: ",
      "Completado: ",
      "Omitido: ",
      "En curso: ",
      "Pendiente: ",
      "Pendiente: ",
    ]);
  });
});

describe("deriveWaitingView copy", () => {
  it("prepares the text before the hub reports", () => {
    const view = deriveWaitingView(beginAnalysisWaiting(), 0);

    expect(view.headline).toBe("Preparando tu texto");
    expect(view.detail).toBe("Abriendo el manuscrito en Stylistic Hub…");
    expect(view.sections).toBeNull();
    expect(view.categories).toBeNull();
  });

  it("speaks of the instructions during the instructions pass, section by section", () => {
    const detail = (section: "reading" | "writing" | "checking") =>
      deriveWaitingView(stateAfter([at("instructions", section), 1]), 0).detail;

    expect(deriveWaitingView(stateAfter([at("instructions", "reading"), 1]), 0).headline).toBe(
      "Aplicando tus instrucciones"
    );
    expect(detail("reading")).toBe("Leyendo tus instrucciones con calma…");
    expect(detail("writing")).toBe("Tomando nota de cómo quieres tu texto…");
    expect(detail("checking")).toBe("Asegurándonos de no olvidar ninguna…");
  });

  it("speaks of the quick checks, without section pills, while they run", () => {
    const view = deriveWaitingView(stateAfter([at("static-check", "checking"), 1]), 0);

    expect(view.headline).toBe("Revisión rápida");
    expect(view.detail).toBe("Ortografía, frases gastadas y hábitos de estilo. Sin IA.");
    expect(view.sections).toBeNull();
    expect(view.categories).toBeNull();
    expect(view.announcement).toBe("Revisión rápida");
  });

  it("speaks of the style during the correction pass", () => {
    const view = (section: "writing" | "checking") =>
      deriveWaitingView(stateAfter([at("correction", section), 1]), 0);

    expect(view("writing").headline).toBe("Corrigiendo tu estilo");
    expect(view("writing").detail).toBe("Anotando sugerencias al margen…");
    expect(view("checking").detail).toBe("Una última lectura antes de entregártelas…");
  });

  it("prepares the text, on the Texto node, while the hub has no part running", () => {
    const state = stateAfter([{ progress: null, profile: "unchanged" }, 1]);
    const view = deriveWaitingView(state, 0);

    expect(view.headline).toBe("Preparando tu texto");
    expect(view.detail).toBe("Abriendo el manuscrito en Stylistic Hub…");
    expect(view.sections).toBeNull();
    expect(statuses(state)[0]).toBe("active");
  });

  it("validates, then marks, with the position of the suggestion", () => {
    const locating = deriveWaitingView(enterAnalysisLocating(beginAnalysisWaiting()), 0);
    const second = deriveWaitingView(marking(suggestion({ id: "b" }), 2, 5, [suggestion()]), 0);

    expect(locating.headline).toBe("Sugerencias validadas");
    expect(locating.detail).toBe("Ubicándolas en tu documento.");
    expect(second.headline).toBe("Marcando cambios en Word");
    expect(second.detail).toBe("1 de 5");
  });

  it("never uses the word modelo", () => {
    const texts = [
      deriveWaitingView(beginAnalysisWaiting(), 0),
      deriveWaitingView(stateAfter([at("instructions", "reading"), 1]), 0),
      deriveWaitingView(stateAfter([at("correction", "writing"), 1]), 5000),
      deriveWaitingView(marking(suggestion(), 1, 2), 0),
    ].map((view) => JSON.stringify(view).toLowerCase());

    expect(texts.every((text) => !text.includes("modelo"))).toBe(true);
  });

  it("announces the headline and the section, never counts", () => {
    const announce = (state: AnalysisWaitingState) => deriveWaitingView(state, 0).announcement;

    expect(announce(beginAnalysisWaiting())).toBe("Preparando tu texto");
    expect(announce(stateAfter([at("correction", "writing"), 1]))).toBe(
      "Corrigiendo tu estilo. Anotando"
    );
    expect(announce(marking(suggestion(), 3, 20))).toBe("Marcando cambios en Word");
  });
});

describe("deriveWaitingView section pills", () => {
  it("lists Leyendo, Anotando and Repasando with what is done, current and next", () => {
    const view = deriveWaitingView(stateAfter([at("correction", "writing"), 1]), 0);

    expect(view.sections).toEqual([
      { section: "reading", label: "Leyendo", status: "done", srPrefix: "Hecho: " },
      { section: "writing", label: "Anotando", status: "active", srPrefix: "Ahora: " },
      { section: "checking", label: "Repasando", status: "pending", srPrefix: "Después: " },
    ]);
  });

  it("hides the pills while Word locates and marks", () => {
    expect(deriveWaitingView(marking(suggestion(), 1, 1), 0).sections).toBeNull();
  });
});

describe("deriveWaitingView illustrative layer", () => {
  const reading = stateAfter([at("correction", "reading"), 1000]);
  const writing = stateAfter(
    [at("correction", "reading"), 1000],
    [at("correction", "writing"), 5000]
  );

  it("rotates the category pills every 2.6 seconds while reading, with the matching line", () => {
    const view = (nowMs: number) => deriveWaitingView(reading, nowMs);
    const focused = (nowMs: number) =>
      view(nowMs).categories?.find((pill) => pill.tone === "focus")?.label;

    expect(focused(1000)).toBe("Estilo");
    expect(focused(3599)).toBe("Estilo");
    expect(focused(3600)).toBe("Puntuación");
    expect(focused(1000 + 6 * 2600)).toBe("Estilo");
    expect(view(3600).detail).toBe("Revisando cada coma y cada raya…");
    expect(view(1000).detail).toBe("Afinando el ritmo de tus frases…");
    expect(view(1000).categories).toHaveLength(6);
  });

  it("shows no categories during the instructions pass", () => {
    const view = deriveWaitingView(stateAfter([at("instructions", "writing"), 1]), 99_999);

    expect(view.categories).toBeNull();
    expect(view.stage.toast).toBeNull();
  });

  it("raises a +1 toast at a deterministic, uneven pace while writing", () => {
    const toastAt = (nowMs: number) => deriveWaitingView(writing, nowMs).stage.toast;

    expect(toastAt(5000)).toBeNull();
    expect(toastAt(5000 + 1400)).toEqual({ key: 0, text: "+1 Ortografía" });
    expect(toastAt(5000 + 1400 + 1800)).toBeNull();
    expect(toastAt(5000 + 1400 + 2000)).toBeNull();
    expect(toastAt(5000 + 3800)).toEqual({ key: 1, text: "+1 Puntuación" });
    expect(deriveWaitingView(writing, 5000 + 1400)).toEqual(
      deriveWaitingView(writing, 5000 + 1400)
    );
  });

  it("lights the category of the fresh toast and keeps the ones already seen", () => {
    const pills = (nowMs: number) => deriveWaitingView(writing, nowMs).categories;

    const fresh = pills(5000 + 1400);
    expect(fresh?.find((pill) => pill.tone === "lit")?.label).toBe("Ortografía");

    const later = pills(5000 + 3800);
    expect(later?.find((pill) => pill.tone === "lit")?.label).toBe("Puntuación");
    expect(later?.find((pill) => pill.label === "Ortografía")?.tone).toBe("seen");
  });

  it("sketches one amber mark on the page per beat, up to the lines the page has", () => {
    const marks = (nowMs: number) => deriveWaitingView(writing, nowMs).stage.marks;

    expect(marks(5000)).toHaveLength(0);
    expect(marks(5000 + 1400)).toEqual([{ x: 128, y: 80, width: 9, tone: "sketch" }]);
    expect(marks(5000 + 600_000)).toHaveLength(20);
  });

  it("keeps the sketch on the page while the answer is checked", () => {
    const checking = recordAnalysisView(writing, at("correction", "checking"), 5000 + 4650);
    const view = deriveWaitingView(checking, 5000 + 4650 + 60_000);

    expect(view.stage.marks).toHaveLength(2);
    expect(view.categories).toBeNull();
    expect(view.stage.toast).toBeNull();
  });
});

describe("deriveWaitingView quill", () => {
  it("reads, writes or rests to match the section", () => {
    const motion = (
      pass: "instructions" | "correction",
      section: "reading" | "writing" | "checking"
    ) => deriveWaitingView(stateAfter([at(pass, section), 1]), 1).stage;

    expect(motion("correction", "reading")).toMatchObject({
      motion: "reading",
      band: true,
      sweep: false,
      ink: false,
    });
    expect(motion("instructions", "writing")).toMatchObject({
      motion: "writing",
      band: false,
      sweep: false,
      ink: true,
    });
    expect(motion("correction", "checking")).toMatchObject({
      motion: "checking",
      band: false,
      sweep: true,
      ink: false,
    });
    expect(deriveWaitingView(beginAnalysisWaiting(), 0).stage.motion).toBe("resting");
  });

  it("rests at the right of the page until it has a suggestion to mark", () => {
    const stage = deriveWaitingView(enterAnalysisLocating(beginAnalysisWaiting()), 0).stage;

    expect(stage.quill).toEqual({ x: 238, y: 168 });
    expect(stage.scale).toBe(1);
    expect(stage.motion).toBe("resting");
  });

  it("shrinks and visits each suggestion as it is marked", () => {
    const stage = deriveWaitingView(
      marking(suggestion({ id: "b" }), 2, 3, [suggestion()]),
      0
    ).stage;

    expect(stage.scale).toBe(0.7);
    expect(stage.motion).toBe("marking");
    expect(stage.quill).toEqual({ x: 145.5, y: 82 });
    expect(stage.badge).toBe("1/3");
    expect(stage.marks.map((mark) => mark.tone)).toEqual(["marked", "pending", "pending"]);
  });

  it("clamps the marks and the quill to the lines of the page", () => {
    const before = Array.from({ length: 25 }, () => suggestion());
    const stage = deriveWaitingView(marking(suggestion(), 26, 40, before), 0).stage;

    expect(stage.marks).toHaveLength(20);
    expect(stage.quill).toEqual({ x: 184.5, y: 136 });
  });

  it("says a style update is under way while the profile is pending", () => {
    const pending = recordAnalysisView(
      beginAnalysisWaiting(),
      { progress: null, profile: "pending" },
      1
    );
    const note = (state: AnalysisWaitingState) => deriveWaitingView(state, 0).stage.profileNote;

    expect(note(pending)).toBeNull();
    expect(note(enterAnalysisLocating(pending))).toBe("Aprendiendo tu estilo");
    expect(note(enterAnalysisLocating(beginAnalysisWaiting()))).toBeNull();
  });
});

describe("deriveWaitingView marking card", () => {
  it("shows a tracked change with the anchor struck through and the new text", () => {
    const view = deriveWaitingView(marking(suggestion(), 1, 2), 0);

    expect(view.card).toEqual({
      id: "s1",
      category: "Estilo",
      kind: "Cambio con control de cambios",
      isComment: false,
      anchor: "empezó a caminar lentamente",
      suggestedText: "caminó despacio",
      justification: "Más directo.",
    });
  });

  it("shows a comment-only suggestion with the anchor highlighted", () => {
    const comment = suggestion({
      type: "comment-only",
      suggestedText: undefined,
      category: "Léxico",
    });
    const view = deriveWaitingView(marking(comment, 1, 2), 0);

    expect(view.card).toMatchObject({
      category: "Léxico",
      kind: "Comentario al margen",
      isComment: true,
      suggestedText: "",
    });
  });

  it("keeps a category the add-in does not know as the hub wrote it", () => {
    const view = deriveWaitingView(marking(suggestion({ category: " Redundancia " }), 1, 1), 0);

    expect(view.card?.category).toBe("Redundancia");
  });

  it("has no card before the first suggestion", () => {
    const view = deriveWaitingView(enterAnalysisLocating(beginAnalysisWaiting()), 0);

    expect(view.card).toBeNull();
    expect(view.tally).toBeNull();
  });

  it("tallies the categories already marked, never the current one", () => {
    const first = deriveWaitingView(marking(suggestion(), 1, 4), 0);
    const fourth = deriveWaitingView(
      marking(suggestion({ category: "Gramática" }), 4, 4, [
        suggestion({ category: "estilo" }),
        suggestion({ category: "Puntuación" }),
        suggestion({ category: "Estilo" }),
      ]),
      0
    );

    expect(first.tally).toBe("Llevando cada sugerencia a su lugar…");
    expect(fourth.tally).toBe("En tu documento: Estilo 2 · Puntuación 1");
  });

  it("asks for the instructions excerpt only during the instructions pass", () => {
    const flag = (state: AnalysisWaitingState) => deriveWaitingView(state, 0).showInstructions;

    expect(flag(stateAfter([at("instructions", "reading"), 1]))).toBe(true);
    expect(flag(stateAfter([at("correction", "reading"), 1]))).toBe(false);
    expect(flag(beginAnalysisWaiting())).toBe(false);
  });
});

describe("deriveWaitingView document name and cancel hints", () => {
  it("carries the document name once Word gave it, and none before", () => {
    const named = recordDocumentTitle(beginAnalysisWaiting(), "Segundo Arco – Primera Parte");

    expect(deriveWaitingView(beginAnalysisWaiting(), 0).documentTitle).toBeNull();
    expect(deriveWaitingView(named, 0).documentTitle).toBe("Segundo Arco – Primera Parte");
  });

  it("promises nothing under Cancelar before marking, and warns that the progress is lost", () => {
    const view = deriveWaitingView(stateAfter([at("correction", "writing"), 1]), 0);

    expect(view.cancelHint.ask).toBeNull();
    expect(view.cancelHint.confirm).toBe("Se pierde lo que ya llevamos corregido.");
  });

  it("says the marked changes are kept while Word marks", () => {
    const view = deriveWaitingView(marking(suggestion(), 1, 2), 0);

    expect(view.cancelHint.ask).toBe("Si cancelas ahora, se conservan los cambios ya marcados.");
    expect(view.cancelHint.confirm).toBe("Se conservan los cambios ya marcados.");
  });
});
