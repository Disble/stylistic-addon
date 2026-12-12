import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { installRejectingWord } from "./WordAdapterTestHelper";
import { WordAdapter } from "../WordAdapter";

/** Pending comment fixture inserted by the tests. */
const COMMENTS = [{ suggestionId: "s-1", tag: "stylistic:track-change:s-1", content: "c" }];

describe("WordAdapter.insertPendingComments", () => {
  beforeEach(() => {
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("inserts the deferred comments in one Word.run and never rejects when Word fails", async () => {
    const run = installRejectingWord(new Error("layout exploded"));

    await expect(new WordAdapter().insertPendingComments(COMMENTS)).resolves.toBeUndefined();

    expect(run).toHaveBeenCalledOnce();
    expect(console.warn).toHaveBeenCalledWith(expect.stringContaining("layout exploded"));
  });

  it("does not open a Word.run when there is nothing to insert", async () => {
    const run = installRejectingWord(new Error("unused"));

    await new WordAdapter().insertPendingComments([]);

    expect(run).not.toHaveBeenCalled();
  });
});
