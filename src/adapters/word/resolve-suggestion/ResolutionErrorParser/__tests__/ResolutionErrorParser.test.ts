import { describe, expect, it } from "vitest";
import { ResolutionErrorSerializer } from "../ResolutionErrorParser";

describe("ResolutionErrorSerializer.stringify", () => {
  it("returns the message of an Error and the text of a thrown string", () => {
    const serializer = new ResolutionErrorSerializer();

    expect(serializer.stringify(new Error("host failed"))).toBe("host failed");
    expect(serializer.stringify("plain failure")).toBe("plain failure");
  });
});

describe("ResolutionErrorSerializer.serialize", () => {
  it("keeps every Office.js diagnostic field and trims the stack to five non-blank lines", () => {
    const serializer = new ResolutionErrorSerializer();
    const stack = [
      "  Error: boom  ",
      "",
      "   at one",
      "at two",
      "at three",
      "at four",
      "at five",
      "at six",
    ].join("\r\n");

    const result = serializer.serialize({
      message: "Word rejected the call",
      name: "OfficeExtension.Error",
      code: "GeneralException",
      debugInfo: { errorLocation: "Range.delete" },
      traceMessages: ["trace-1"],
      stack,
    });

    expect(result).toEqual({
      message: "Word rejected the call",
      name: "OfficeExtension.Error",
      code: "GeneralException",
      debugInfo: { errorLocation: "Range.delete" },
      traceMessages: ["trace-1"],
      stackPreview: ["Error: boom", "at one", "at two", "at three", "at four"],
    });
  });

  it("accepts a numeric code", () => {
    const serializer = new ResolutionErrorSerializer();

    expect(serializer.serialize({ message: "numeric", code: 5012 })).toEqual({
      message: "numeric",
      code: 5012,
    });
  });

  it("returns only the message for a thrown primitive", () => {
    const serializer = new ResolutionErrorSerializer();

    expect(serializer.serialize("just text")).toEqual({ message: "just text" });
  });

  it("falls back to the stable stringified error when the message is empty", () => {
    const serializer = new ResolutionErrorSerializer();

    expect(serializer.serialize({ message: "", code: 77 })).toEqual({
      message: "77",
      code: 77,
    });
  });

  it("omits fields with unusable types and a stack that has no readable lines", () => {
    const serializer = new ResolutionErrorSerializer();

    const result = serializer.serialize({
      message: "odd shape",
      name: "",
      code: true,
      stack: "  \n \r\n  ",
    });

    expect(result).toEqual({ message: "odd shape" });
  });

  it("ignores a stack that is not a string", () => {
    const serializer = new ResolutionErrorSerializer();

    expect(serializer.serialize({ message: "no stack", stack: 42 })).toEqual({
      message: "no stack",
    });
  });
});
