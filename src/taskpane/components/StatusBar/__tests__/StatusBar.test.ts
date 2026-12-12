import { describe, expect, it, vi } from "vitest";

vi.mock("../StatusBar.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useStatusBarStyles: () => styleSlots() };
});

import type { TaskpaneStatusType } from "../../../TaskpaneShellStore";
import { StatusBar } from "../StatusBar";
import { getStatusBarIntent } from "../StatusBar.helpers";

describe("getStatusBarIntent", () => {
  it("maps each status type to the matching message-bar intent", () => {
    expect(getStatusBarIntent("success")).toBe("success");
    expect(getStatusBarIntent("error")).toBe("error");
  });

  it("falls back to an informational intent for an unknown type", () => {
    expect(getStatusBarIntent("desconocido" as TaskpaneStatusType)).toBe("info");
  });
});

describe("StatusBar", () => {
  it("renders nothing while the status is hidden", () => {
    expect(StatusBar({ status: { message: "Listo", type: "success", visible: false } })).toBeNull();
  });

  it("renders the message with the intent of its status type", () => {
    const view = StatusBar({ status: { message: "Falló", type: "error", visible: true } });

    expect(view?.props["data-testid"]).toBe("status-bar");
    expect(view?.props.intent).toBe("error");
    expect(view?.props.className).toBe("root");
    expect(view?.props.children.props.children).toBe("Falló");
  });
});
