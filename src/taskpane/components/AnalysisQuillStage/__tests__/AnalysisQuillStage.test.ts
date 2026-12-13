import { describe, expect, it, vi } from "vitest";
import { findByTestId, getByTestId } from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../AnalysisQuillStage.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useAnalysisQuillStageStyles: () => styleSlots() };
});

import type { StageView } from "../../../AnalysisWaitingView";
import { AnalysisQuillStage } from "../AnalysisQuillStage";

/** A stage at rest, which each test overrides. */
const REST: StageView = {
  motion: "resting",
  scale: 1,
  ink: false,
  band: false,
  sweep: false,
  marks: [],
  quill: { x: 238, y: 168 },
  toast: null,
  badge: null,
  profileNote: null,
};

/** Renders the stage with the given overrides. */
function render(overrides: Partial<StageView> = {}) {
  return AnalysisQuillStage({ stage: { ...REST, ...overrides }, label: "Corrigiendo tu estilo" });
}

describe("AnalysisQuillStage", () => {
  it("labels the drawing for a screen reader and reports how the quill moves", () => {
    const view = render({ motion: "reading" });

    expect(getByTestId(view, "analysis-quill-stage").props["data-motion"]).toBe("reading");
    expect(getByTestId(view, "analysis-quill-stage-svg").props["aria-label"]).toBe(
      "Corrigiendo tu estilo"
    );
  });

  it("rests the quill where the stage says, and sways it", () => {
    const quill = getByTestId(render(), "analysis-quill");

    expect(quill.props.style.transform).toBe("translate(238px, 168px)");
    expect(quill.props.className).toBe("quill");
    expect(getByTestId(render(), "analysis-quill-sway").props.className).toBe("bob");
  });

  it("twinkles the corner star only while the quill is not writing", () => {
    const star = (view: unknown) => getByTestId(view, "analysis-quill-corner-star").props.className;

    expect(star(render())).toBe("twinkle");
    expect(star(render({ motion: "reading" }))).toBe("twinkle");
    expect(star(render({ motion: "writing", ink: true }))).toBeUndefined();
  });

  it("lets the quill write, with its ink, without swaying", () => {
    const view = render({ motion: "writing", ink: true });

    expect(getByTestId(view, "analysis-quill").props.className).toBe("quill quillWrite");
    expect(getByTestId(view, "analysis-quill-sway").props.className).toBeUndefined();
    expect(findByTestId(view, "analysis-quill-ink").map((ink) => ink.props.className)).toEqual([
      "ink0",
      "ink1",
      "ink2",
      "ink3",
    ]);
  });

  it("draws no ink while the quill does not write", () => {
    expect(findByTestId(render(), "analysis-quill-ink")).toHaveLength(0);
  });

  it("reads with a line band and checks with a sweep", () => {
    const reading = render({ motion: "reading", band: true });
    const checking = render({ motion: "checking", sweep: true });

    expect(getByTestId(reading, "analysis-quill").props.className).toBe("quill quillRead");
    expect(findByTestId(reading, "analysis-quill-band")).toHaveLength(1);
    expect(findByTestId(reading, "analysis-quill-sweep")).toHaveLength(0);
    expect(findByTestId(checking, "analysis-quill-sweep")).toHaveLength(1);
    expect(findByTestId(checking, "analysis-quill-band")).toHaveLength(0);
  });

  it("paints sketch and pending marks amber, and marked ones blue", () => {
    const view = render({
      marks: [
        { x: 128, y: 80, width: 9, tone: "sketch" },
        { x: 141, y: 80, width: 9, tone: "pending" },
        { x: 154, y: 80, width: 9, tone: "marked" },
      ],
    });

    expect(findByTestId(view, "analysis-quill-mark").map((mark) => mark.props.fill)).toEqual([
      "#D9984F",
      "#D9984F",
      "#0F6CBD",
    ]);
  });

  it("shows the +1 notice only when there is one, replaying it for each new key", () => {
    expect(findByTestId(render(), "analysis-quill-toast")).toHaveLength(0);

    const toast = getByTestId(
      render({ toast: { key: 3, text: "+1 Estilo" } }),
      "analysis-quill-toast"
    );
    expect(toast.key).toBe("3");
    expect(toast.props.children[1]).toBe("+1 Estilo");
  });

  it("shows the marked count badge and the profile note when there are any", () => {
    const view = render({ badge: "4/20", profileNote: "Aprendiendo tu estilo" });

    expect(getByTestId(view, "analysis-quill-badge").props.children).toBe("4/20");
    expect(getByTestId(view, "analysis-quill-profile").props.children[1]).toBe(
      "Aprendiendo tu estilo"
    );
    expect(findByTestId(render(), "analysis-quill-badge")).toHaveLength(0);
    expect(findByTestId(render(), "analysis-quill-profile")).toHaveLength(0);
  });

  it("shrinks the drawing and its room while Word marks", () => {
    const view = render({ scale: 0.7 });

    expect(getByTestId(view, "analysis-quill-stage-svg").props.style.transform).toBe("scale(0.7)");
    expect(getByTestId(view, "analysis-quill-stage").props.style.height).toBe("165.2px");
  });
});
