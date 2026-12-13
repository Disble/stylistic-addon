import { describe, expect, it, vi } from "vitest";
import { findByTestId, findElements, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

/** Mutable model the mocked hook hands to the hero, plus the spies behind it. */
const model = vi.hoisted(() => ({
  current: undefined as unknown,
}));

vi.mock("../AnalysisProgressHero.hooks", () => ({
  useAnalysisProgressHero: () => model.current,
}));

import {
  beginAnalysisWaiting,
  enterAnalysisLocating,
  recordAnalysisView,
  recordDocumentTitle,
  recordSuggestionMarking,
} from "../../../AnalysisWaitingState";
import type { AnalysisWaitingState } from "../../../AnalysisWaitingState";
import { deriveWaitingView } from "../../../AnalysisWaitingView";
import { styleSlots } from "../../../__tests__/StyleSlotsTestHelper";
import { AnalysisHeroMagic } from "../../AnalysisHeroMagic";
import { AnalysisProgressHero } from "../AnalysisProgressHero";
import type { AnalysisProgressHeroProps } from "../AnalysisProgressHero.types";

/** Builds the hero props around a progress payload, with spies for both actions. */
function makeProps(
  progress: Partial<AnalysisProgressHeroProps["progress"]> = {},
  session: Partial<AnalysisProgressHeroProps["progress"]["asyncSession"]> = {},
  waiting: AnalysisWaitingState = beginAnalysisWaiting(0)
) {
  const onCancelAnalysis = vi.fn();
  const onRetryAnalysisQuery = vi.fn();
  const props: AnalysisProgressHeroProps = {
    onCancelAnalysis,
    onRetryAnalysisQuery,
    loadPreferences: vi.fn(),
    waiting,
    progress: {
      message: "Analizando",
      visible: true,
      asyncSession: {
        phase: "idle",
        isSelection: false,
        activeAnalysisId: null,
        retryableAnalysisId: null,
        ...session,
      },
      ...progress,
    },
  };
  return { props, onCancelAnalysis, onRetryAnalysisQuery };
}

/** Sets what the hook returns for the next render, with spies for the cancel steps. */
function useModel(
  waiting: AnalysisWaitingState,
  overrides: { isConfirming?: boolean; instructions?: string | null } = {}
) {
  const cancel = {
    isConfirming: overrides.isConfirming ?? false,
    ask: vi.fn(),
    keepWaiting: vi.fn(),
    confirm: vi.fn(),
  };
  model.current = {
    classes: styleSlots(),
    view: deriveWaitingView(waiting, 0),
    instructions: overrides.instructions ?? null,
    cancel,
  };
  return cancel;
}

/** A waiting state in the correction pass, reading. */
function correcting(section: "reading" | "writing" = "reading"): AnalysisWaitingState {
  return recordAnalysisView(
    beginAnalysisWaiting(0),
    { progress: { pass: "correction", section }, profile: "unchanged" },
    0
  );
}

describe("AnalysisProgressHero", () => {
  it("renders nothing while the progress is hidden", () => {
    useModel(beginAnalysisWaiting(0));

    expect(AnalysisProgressHero(makeProps({ visible: false }).props)).toBeNull();
  });

  it("describes the wait with a title, the headline and the detail", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(makeProps().props);

    expect(view?.props["data-testid"]).toBe("analysis-progress-hero");
    expect(getByTestId(view, "analysis-progress-hero-title").props.children).toBe(
      "Analizando tu texto"
    );
    expect(getByTestId(view, "analysis-progress-hero-headline").props.children).toBe(
      "Preparando tu texto"
    );
    expect(getByTestId(view, "analysis-progress-hero-detail").props.children).toBe(
      "Abriendo el manuscrito en Stylistic Hub…"
    );
  });

  it("puts the title and the elapsed time in one header row, with the document name under the title", () => {
    useModel(recordDocumentTitle(beginAnalysisWaiting(0), "Segundo Arco – Primera Parte"));
    const view = AnalysisProgressHero(makeProps().props);
    const [header] = findElements(
      view,
      (element) => element.props["data-testid"] === "analysis-progress-hero-header"
    );

    expect(findByTestId(header, "analysis-progress-hero-title")).toHaveLength(1);
    expect(findByTestId(header, "analysis-progress-hero-elapsed")).toHaveLength(1);
    expect(getByTestId(header, "analysis-progress-hero-document").props.children).toBe(
      "Segundo Arco – Primera Parte"
    );
  });

  it("hides the document name when Word gave none", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(makeProps().props);

    expect(findByTestId(view, "analysis-progress-hero-document")).toHaveLength(0);
  });

  it("prepares the text while the hub has no part running, whatever the pipeline says", () => {
    useModel(
      recordAnalysisView(beginAnalysisWaiting(0), { progress: null, profile: "unchanged" }, 0)
    );
    const view = AnalysisProgressHero(
      makeProps({ message: "Fragmentos terminados: 0 de 1." }).props
    );

    expect(getByTestId(view, "analysis-progress-hero-headline").props.children).toBe(
      "Preparando tu texto"
    );
    expect(getByTestId(view, "analysis-progress-hero-detail").props.children).toBe(
      "Abriendo el manuscrito en Stylistic Hub…"
    );
  });

  it("draws the quill stage and the journey, with no wand and no progress bar", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(makeProps().props);

    expect(findElements(view, (element) => element.type === AnalysisHeroMagic)).toHaveLength(0);
    expect(findByTestId(view, "analysis-progress-hero-bar")).toHaveLength(0);
    expect(findElements(view, (element) => element.props.stage !== undefined)).toHaveLength(1);
    expect(findElements(view, (element) => element.props.nodes !== undefined)).toHaveLength(1);
  });

  it("shows the elapsed time, spoken as such", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(makeProps().props);

    expect(getByTestId(view, "analysis-progress-hero-elapsed").props.children).toEqual([
      expect.objectContaining({
        props: expect.objectContaining({ children: "Tiempo transcurrido: " }),
      }),
      "0:00",
    ]);
  });

  it("shows the section pills during a pass and the category pills while correcting", () => {
    useModel(correcting("writing"));
    const view = AnalysisProgressHero(makeProps().props);

    expect(findElements(view, (element) => element.props.sections !== undefined)).toHaveLength(1);
    expect(findElements(view, (element) => element.props.categories !== undefined)).toHaveLength(1);
  });

  it("shows neither pills nor card before the hub reports", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(makeProps().props);

    expect(findElements(view, (element) => element.props.sections !== undefined)).toHaveLength(0);
    expect(findElements(view, (element) => element.props.categories !== undefined)).toHaveLength(0);
    expect(findElements(view, (element) => element.props.card !== undefined)).toHaveLength(0);
  });

  it("quotes the saved instructions during the instructions pass, and only when there are some", () => {
    const waiting = recordAnalysisView(
      beginAnalysisWaiting(0),
      { progress: { pass: "instructions", section: "reading" }, profile: "unchanged" },
      0
    );
    useModel(waiting, { instructions: "Respeta los regionalismos." });
    const withText = AnalysisProgressHero(makeProps().props);
    useModel(waiting, { instructions: null });
    const without = AnalysisProgressHero(makeProps().props);
    useModel(correcting(), { instructions: "Respeta los regionalismos." });
    const correction = AnalysisProgressHero(makeProps().props);

    const excerpt = (view: unknown) =>
      findElements(view, (element) => element.props.text !== undefined);
    expect(excerpt(withText)).toHaveLength(1);
    expect(excerpt(withText)[0].props.text).toBe("Respeta los regionalismos.");
    expect(excerpt(without)).toHaveLength(0);
    expect(excerpt(correction)).toHaveLength(0);
  });

  it("shows the suggestion being marked with the tally of the marked ones", () => {
    const first = {
      suggestion: {
        id: "s1",
        context: "c",
        anchor: "a",
        suggestedText: "b",
        justification: "j",
        category: "estilo",
        severity: "low" as const,
        type: "track-change" as const,
      },
      position: 1,
      total: 2,
    };
    useModel(recordSuggestionMarking(enterAnalysisLocating(beginAnalysisWaiting(0)), first));
    const view = AnalysisProgressHero(makeProps().props);
    const [card] = findElements(view, (element) => element.props.card !== undefined);

    expect(card.props.card.category).toBe("Estilo");
    expect(card.props.tally).toBe("Llevando cada sugerencia a su lugar…");
    expect(getByTestId(view, "analysis-progress-hero-headline").props.children).toBe(
      "Marcando cambios en Word"
    );
  });

  it("keeps exactly one polite live region, announcing the headline and the section", () => {
    useModel(correcting("writing"));
    const view = AnalysisProgressHero(makeProps().props);
    const live = findElements(view, (element) => element.props["aria-live"] !== undefined);

    expect(live).toHaveLength(1);
    expect(live[0].props["aria-live"]).toBe("polite");
    expect(live[0].props.role).toBe("status");
    expect(live[0].props.children).toBe("Corrigiendo tu estilo. Anotando");
  });
});

/** A waiting state with Word marking its first suggestion. */
function markingState(): AnalysisWaitingState {
  return recordSuggestionMarking(enterAnalysisLocating(beginAnalysisWaiting(0)), {
    suggestion: {
      id: "s1",
      context: "c",
      anchor: "a",
      suggestedText: "b",
      justification: "j",
      category: "estilo",
      severity: "low",
      type: "track-change",
    },
    position: 1,
    total: 2,
  });
}

describe("AnalysisProgressHero actions", () => {
  it("offers no action while nothing can be cancelled or retried", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(makeProps().props);

    expect(findByTestId(view, "analysis-progress-hero-cancel-button")).toHaveLength(0);
    expect(findByTestId(view, "analysis-progress-hero-retry-query-button")).toHaveLength(0);
  });

  it("offers Cancelar while polling a known run, and only asks to confirm on click", () => {
    const cancel = useModel(beginAnalysisWaiting(0));
    const { props, onCancelAnalysis } = makeProps(
      {},
      { phase: "polling", activeAnalysisId: "run-1" }
    );
    const button = getByTestId(AnalysisProgressHero(props), "analysis-progress-hero-cancel-button");

    expect(button.props.appearance).toBe("secondary");
    button.props.onClick();

    expect(cancel.ask).toHaveBeenCalledTimes(1);
    expect(onCancelAnalysis).not.toHaveBeenCalled();
  });

  it("does not offer Cancelar while polling without an active run", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(makeProps({}, { phase: "polling" }).props);

    expect(findByTestId(view, "analysis-progress-hero-cancel-button")).toHaveLength(0);
  });

  it("asks Seguir esperando or Sí, cancelar, with the hint, once the user asked to cancel", () => {
    const cancel = useModel(beginAnalysisWaiting(0), { isConfirming: true });
    const view = AnalysisProgressHero(
      makeProps({}, { phase: "polling", activeAnalysisId: "run-1" }).props
    );
    const keep = getByTestId(view, "analysis-progress-hero-keep-waiting-button");
    const confirm = getByTestId(view, "analysis-progress-hero-confirm-cancel-button");

    expect(keep.props.children).toBe("Seguir esperando");
    expect(keep.props.appearance).toBe("primary");
    expect(confirm.props.children).toBe("Sí, cancelar");
    expect(getByTestId(view, "analysis-progress-hero-cancel-hint").props.children).toBe(
      "Se pierde lo que ya llevamos corregido."
    );
    expect(findByTestId(view, "analysis-progress-hero-cancel-button")).toHaveLength(0);

    keep.props.onClick();
    expect(cancel.keepWaiting).toHaveBeenCalledTimes(1);
    confirm.props.onClick();
    expect(cancel.confirm).toHaveBeenCalledTimes(1);
  });

  it("keeps quiet under Cancelar before marking, and promises the marked changes while Word marks", () => {
    const polling = { phase: "polling" as const, activeAnalysisId: "run-1" };
    useModel(beginAnalysisWaiting(0));
    const before = AnalysisProgressHero(makeProps({}, polling).props);
    useModel(markingState());
    const during = AnalysisProgressHero(makeProps({}, polling).props);

    expect(findByTestId(before, "analysis-progress-hero-cancel-hint")).toHaveLength(0);
    expect(getByTestId(during, "analysis-progress-hero-cancel-hint").props.children).toBe(
      "Si cancelas ahora, se conservan los cambios ya marcados."
    );
  });

  it("says the marked changes are kept when confirming a cancel while Word marks", () => {
    useModel(markingState(), { isConfirming: true });
    const view = AnalysisProgressHero(
      makeProps({}, { phase: "polling", activeAnalysisId: "run-1" }).props
    );

    expect(getByTestId(view, "analysis-progress-hero-cancel-hint").props.children).toBe(
      "Se conservan los cambios ya marcados."
    );
  });

  it("offers Reintentar consulta after a retryable failure, and queries again", () => {
    useModel(beginAnalysisWaiting(0));
    const { props, onCancelAnalysis, onRetryAnalysisQuery } = makeProps(
      {},
      { phase: "retryable-failure", retryableAnalysisId: "run-1" }
    );
    const view = AnalysisProgressHero(props);

    getByTestId(view, "analysis-progress-hero-retry-query-button").props.onClick();

    expect(onRetryAnalysisQuery).toHaveBeenCalledTimes(1);
    expect(onCancelAnalysis).not.toHaveBeenCalled();
  });

  it("replaces Cancelar with the retry once the run ended retryable, whatever its active id", () => {
    useModel(beginAnalysisWaiting(0));
    const view = AnalysisProgressHero(
      makeProps(
        {},
        { phase: "retryable-failure", retryableAnalysisId: "run-1", activeAnalysisId: "run-1" }
      ).props
    );

    expect(findByTestId(view, "analysis-progress-hero-cancel-button")).toHaveLength(0);
    expect(findByTestId(view, "analysis-progress-hero-retry-query-button")).toHaveLength(1);
  });
});
