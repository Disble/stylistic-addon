import { describe, expect, it } from "vitest";
import { readUnknownRecordProperty, stringifyUnknownError } from "../UnknownError.helpers";

describe("readUnknownRecordProperty", () => {
  it("reads a property from an object", () => {
    expect(readUnknownRecordProperty({ code: 7 }, "code")).toBe(7);
  });

  it("returns undefined for non-objects and null", () => {
    expect(readUnknownRecordProperty("x", "length")).toBeUndefined();
    expect(readUnknownRecordProperty(null, "code")).toBeUndefined();
  });

  it("returns undefined when the getter throws", () => {
    const hostile = {
      get code(): never {
        throw new Error("nope");
      },
    };

    expect(readUnknownRecordProperty(hostile, "code")).toBeUndefined();
  });
});

describe("stringifyUnknownError", () => {
  it("uses the message of Error instances", () => {
    expect(stringifyUnknownError(new Error("boom"))).toBe("boom");
  });

  it("returns strings as they are", () => {
    expect(stringifyUnknownError("plain")).toBe("plain");
  });

  it("stringifies number, boolean and bigint primitives", () => {
    expect(stringifyUnknownError(42)).toBe("42");
    expect(stringifyUnknownError(false)).toBe("false");
    expect(stringifyUnknownError(BigInt(10))).toBe("10");
  });

  it("describes symbols with and without a description", () => {
    expect(stringifyUnknownError(Symbol("tag"))).toBe("Symbol(tag)");
    expect(stringifyUnknownError(Symbol())).toBe("Symbol()");
  });

  it("uses a non-blank message property of a plain object", () => {
    expect(stringifyUnknownError({ message: "from object" })).toBe("from object");
  });

  it("uses a string or numeric code when the message is blank or missing", () => {
    expect(stringifyUnknownError({ message: "  ", code: "E_BAD" })).toBe("E_BAD");
    expect(stringifyUnknownError({ code: 12 })).toBe("12");
  });

  it("serializes other objects as JSON", () => {
    expect(stringifyUnknownError({ a: 1 })).toBe('{"a":1}');
  });

  it("reports an opaque object when it is empty or cannot be serialized", () => {
    expect(stringifyUnknownError({})).toBe("Unknown object error");
    const circular: Record<string, unknown> = {};
    circular.self = circular;
    expect(stringifyUnknownError(circular)).toBe("Unknown object error");
  });

  it("reports an unknown error for undefined and null", () => {
    expect(stringifyUnknownError(undefined)).toBe("Unknown error");
    expect(stringifyUnknownError(null)).toBe("Unknown error");
  });
});
