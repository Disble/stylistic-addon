import { afterEach, beforeEach, describe, expect, it } from "vitest";

import { closeReview } from "../TaskpaneReviewClosing";
import { getTaskpaneShellState, resetTaskpaneShellState } from "../TaskpaneShellStore";

describe("closeReview", () => {
  beforeEach(() => {
    resetTaskpaneShellState();
  });

  afterEach(() => {
    resetTaskpaneShellState();
  });

  it("marks the review closed once the memory was cleared", async () => {
    await expect(closeReview(async () => true)).resolves.toBe(true);

    expect(getTaskpaneShellState().isReviewClosed).toBe(true);
    expect(getTaskpaneShellState().status.visible).toBe(false);
  });

  it("keeps the review open and says why when the clear is refused", async () => {
    await expect(closeReview(async () => false)).resolves.toBe(false);

    expect(getTaskpaneShellState().isReviewClosed).toBe(false);
    expect(getTaskpaneShellState().status).toMatchObject({
      visible: true,
      type: "error",
      message: "No se pudo borrar la memoria. Inténtalo de nuevo.",
    });
  });

  it("keeps the review open when the clear throws", async () => {
    await expect(
      closeReview(async () => {
        throw new Error("boom");
      })
    ).resolves.toBe(false);

    expect(getTaskpaneShellState().isReviewClosed).toBe(false);
    expect(getTaskpaneShellState().status.type).toBe("error");
  });
});
