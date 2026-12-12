import { afterEach, describe, expect, it } from "vitest";

import {
  getSelectionPreviewState,
  resetSelectionPreviewState,
  setSelectionPreviewSnapshot,
} from "../SelectionPreviewStore/SelectionPreviewStore";
import { toTaskpaneUserMessage } from "../TaskpaneError";
import {
  getTaskpaneViewState,
  resetTaskpaneViewState,
  setTaskpaneView,
} from "../TaskpaneViewStore/TaskpaneViewStore";

/** Builds an Error carrying an Office.js style error code. */
function officeError(code: string, message: string): Error {
  return Object.assign(new Error(message), { code });
}

describe("selection preview store", () => {
  afterEach(resetSelectionPreviewState);

  it("starts without a selection, replaces the snapshot whole and goes back to empty on reset", () => {
    expect(getSelectionPreviewState()).toEqual({ hasSelection: false, charCount: 0, preview: "" });

    setSelectionPreviewSnapshot({ hasSelection: true, charCount: 5, preview: "hola " });
    expect(getSelectionPreviewState()).toEqual({
      hasSelection: true,
      charCount: 5,
      preview: "hola ",
    });

    resetSelectionPreviewState();
    expect(getSelectionPreviewState()).toEqual({ hasSelection: false, charCount: 0, preview: "" });
  });
});

describe("taskpane view store", () => {
  afterEach(resetTaskpaneViewState);

  it("starts on the main view, switches to settings and returns to main on reset", () => {
    expect(getTaskpaneViewState().view).toBe("main");

    setTaskpaneView("settings");
    expect(getTaskpaneViewState().view).toBe("settings");

    resetTaskpaneViewState();
    expect(getTaskpaneViewState().view).toBe("main");
  });
});

describe("toTaskpaneUserMessage", () => {
  it("returns a string failure as it is", () => {
    expect(toTaskpaneUserMessage("falló la red")).toBe("falló la red");
  });

  it("serializes any other non-Error value", () => {
    expect(toTaskpaneUserMessage({ code: 7 })).toBe('{"code":7}');
  });

  it("says the value cannot be serialized when it has a cycle", () => {
    const cyclic: Record<string, unknown> = {};
    cyclic.self = cyclic;

    expect(toTaskpaneUserMessage(cyclic)).toBe("Error no serializable");
  });

  it.each([
    ["AccessDenied", "El documento está protegido o es de solo lectura."],
    ["InvalidArgument", "Argumento inválido al comunicarse con Word."],
    ["ItemNotFound", "No se encontró el elemento solicitado en el documento."],
  ])("translates the Office error code %s", (code, expected) => {
    expect(toTaskpaneUserMessage(officeError(code, "raw"))).toBe(expected);
  });

  it("falls back to the error message for an unknown or missing code", () => {
    expect(toTaskpaneUserMessage(officeError("Other", "mensaje original"))).toBe(
      "mensaje original"
    );
    expect(toTaskpaneUserMessage(new Error("sin código"))).toBe("sin código");
  });
});
