import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { PendingSuggestionComment } from "../../../../../domain/DocumentApplication.types";
import { PendingCommentExecutor } from "../PendingCommentExecutor";

/** Fake range exposing only the comment insertion the executor uses. */
type FakeRange = { insertComment: ReturnType<typeof vi.fn> };

/** Installs a fake Word global whose syncs and tag lookups can be made to fail. */
function installWord(options: { failSyncs?: number[]; missingTags?: string[] } = {}) {
  const ranges = new Map<string, FakeRange>();
  const calls: string[] = [];
  let syncCount = 0;
  const run = vi.fn(async (callback: (context: unknown) => Promise<void>) => {
    const context = {
      document: {
        contentControls: {
          load: vi.fn(() => calls.push("load:contentControls")),
          get items() {
            return ["a", "b", "c"]
              .map((id) => `stylistic:track-change:${id}`)
              .filter((tag) => !options.missingTags?.includes(tag))
              .map((tag) => ({
                tag,
                getRange: () => {
                  calls.push(`range:${tag}`);
                  const range: FakeRange = {
                    insertComment: vi.fn((content: string) =>
                      calls.push(`comment:${tag}:${content}`)
                    ),
                  };
                  ranges.set(tag, range);
                  return range;
                },
              }));
          },
        },
      },
      sync: vi.fn(async () => {
        syncCount += 1;
        calls.push(`sync:${syncCount}`);
        if (options.failSyncs?.includes(syncCount)) {
          throw new Error(`sync ${syncCount} failed`);
        }
      }),
    };
    await callback(context);
  });
  (globalThis as unknown as { Word: unknown }).Word = { run };
  return { run, calls, ranges };
}

/** Builds a pending suggestion comment with the given id. */
function pending(id: string): PendingSuggestionComment {
  return { suggestionId: id, tag: `stylistic:track-change:${id}`, content: `[Estilo]\n${id}` };
}

describe("PendingCommentExecutor", () => {
  beforeEach(() => {
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("resolves the content controls first, then inserts every comment in one sync", async () => {
    const env = installWord();

    await new PendingCommentExecutor().insertAll([pending("a"), pending("b"), pending("c")]);

    expect(env.run).toHaveBeenCalledOnce();
    const syncs = env.calls.filter((call) => call.startsWith("sync:"));
    expect(syncs).toEqual(["sync:1", "sync:2"]);
    const firstComment = env.calls.findIndex((call) => call.startsWith("comment:"));
    expect(firstComment).toBeGreaterThan(env.calls.indexOf("sync:1"));
    expect(env.calls.filter((call) => call.startsWith("comment:"))).toHaveLength(3);
    expect(env.calls[env.calls.length - 1]).toBe("sync:2");
    expect(env.ranges.get("stylistic:track-change:b")?.insertComment).toHaveBeenCalledWith(
      "[Estilo]\nb"
    );
  });

  it("does nothing for an empty list", async () => {
    const env = installWord();

    await new PendingCommentExecutor().insertAll([]);

    expect(env.run).not.toHaveBeenCalled();
  });

  it("skips and logs a suggestion whose content control is missing, inserting the others", async () => {
    const env = installWord({ missingTags: ["stylistic:track-change:a"] });
    const warn = vi.mocked(console.warn);

    await new PendingCommentExecutor().insertAll([pending("a"), pending("b")]);

    expect(env.calls).not.toContain("comment:stylistic:track-change:a:[Estilo]\na");
    expect(env.calls).toContain("comment:stylistic:track-change:b:[Estilo]\nb");
    expect(warn.mock.calls.some(([message]) => String(message).includes('"a"'))).toBe(true);
  });

  it("does not retry when the insert sync throws, so no comment can be inserted twice", async () => {
    const env = installWord({ failSyncs: [2] });
    const warn = vi.mocked(console.warn);

    await expect(
      new PendingCommentExecutor().insertAll([pending("a"), pending("b")])
    ).resolves.toBeUndefined();

    expect(env.run).toHaveBeenCalledOnce();
    expect(env.calls.filter((call) => call.startsWith("comment:"))).toHaveLength(2);
    expect(warn).toHaveBeenCalled();
  });

  it("logs and inserts nothing when resolving the content controls fails", async () => {
    const env = installWord({ failSyncs: [1] });

    await expect(new PendingCommentExecutor().insertAll([pending("a")])).resolves.toBeUndefined();

    expect(env.run).toHaveBeenCalledOnce();
    expect(env.calls.some((call) => call.startsWith("comment:"))).toBe(false);
  });

  it("logs the text of a non-Error rejection from the host", async () => {
    (globalThis as unknown as { Word: unknown }).Word = {
      run: vi.fn().mockRejectedValue("host exploded"),
    };
    const warn = vi.mocked(console.warn);

    await expect(new PendingCommentExecutor().insertAll([pending("a")])).resolves.toBeUndefined();

    expect(warn.mock.calls.some(([message]) => String(message).includes("host exploded"))).toBe(
      true
    );
  });
});
