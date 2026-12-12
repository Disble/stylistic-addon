import { describe, expect, it } from "vitest";
import { stringifyUnknownError } from "../WordTextLocatorAdapter.helpers";

describe("stringifyUnknownError", () => {
  it("reads the message of an Error", () => {
    expect(stringifyUnknownError(new Error("boom"))).toBe("boom");
  });

  it("returns a string error as is", () => {
    expect(stringifyUnknownError("plain failure")).toBe("plain failure");
  });

  it("serializes other values as JSON", () => {
    expect(stringifyUnknownError({ code: "ItemNotFound" })).toBe('{"code":"ItemNotFound"}');
  });

  it("falls back to the object tag when the value cannot be serialized", () => {
    const circular: Record<string, unknown> = {};
    circular.self = circular;

    expect(stringifyUnknownError(circular)).toBe("[object Object]");
  });
});
