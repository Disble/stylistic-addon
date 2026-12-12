import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { makeSuggestion } from "../../../ApplySuggestionCommand/__tests__/ApplySuggestionCommandTestHelper";
import { ApplySuggestionIdentityBuilder } from "../../ApplySuggestionIdentityBuilder";
import { ApplySuggestionOperationalWrapperResolver } from "../ApplySuggestionOperationalWrapperResolver";

/** Message the resolver fails closed with when the anchor is already covered. */
const COVERED_MESSAGE = "Anchor cubierto por un Content Control existente";

/** Fields a fake parent content control can carry. */
type ParentOptions = { tag?: string; title?: string; withRange?: boolean };

/** Builds a fake anchor range around the given parent control (a null object when absent). */
function makeAnchor(parent?: ParentOptions) {
  const created = { tag: "", title: "", appearance: "", cannotDelete: true };
  const parentControl = parent
    ? {
        isNullObject: false,
        tag: parent.tag,
        title: parent.title,
        load: vi.fn(),
        ...(parent.withRange === false ? {} : { getRange: vi.fn() }),
      }
    : { isNullObject: true, load: vi.fn() };
  return {
    created,
    range: {
      parentContentControlOrNullObject: parentControl,
      insertContentControl: vi.fn(() => created),
    } as unknown as Word.Range,
  };
}

/** Fake request context whose syncs always succeed. */
const CONTEXT = { sync: vi.fn().mockResolvedValue(undefined) } as unknown as Word.RequestContext;

describe("ApplySuggestionOperationalWrapperResolver.resolveOperationalWrapper", () => {
  const suggestion = makeSuggestion();
  const identityBuilder = new ApplySuggestionIdentityBuilder();
  const resolver = new ApplySuggestionOperationalWrapperResolver(suggestion, identityBuilder);

  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("creates a hidden tagged wrapper when the anchor has no parent control", async () => {
    const { range, created } = makeAnchor();

    const result = await resolver.resolveOperationalWrapper(CONTEXT, range);

    expect(result).toEqual({ kind: "success", wrapper: created, created: true });
    expect(created.tag).toBe(identityBuilder.buildOperationalWrapperTag(suggestion));
    expect(created.appearance).toBe("Hidden");
    expect(created.cannotDelete).toBe(false);
  });

  it("creates a wrapper inside a foreign control, even one without tag or title", async () => {
    const { range, created } = makeAnchor({});

    await expect(resolver.resolveOperationalWrapper(CONTEXT, range)).resolves.toEqual({
      kind: "success",
      wrapper: created,
      created: true,
    });
  });

  it("fails closed inside a Stylistic control that is not an operational wrapper", async () => {
    const { range } = makeAnchor({ tag: "stylistic:track-change:other", title: "x" });

    await expect(resolver.resolveOperationalWrapper(CONTEXT, range)).resolves.toEqual({
      kind: "error",
      error: COVERED_MESSAGE,
    });
  });

  it("fails closed inside an operational wrapper that has no readable identity", async () => {
    const { range } = makeAnchor({ tag: identityBuilder.buildOperationalWrapperTag(suggestion) });

    await expect(resolver.resolveOperationalWrapper(CONTEXT, range)).resolves.toEqual({
      kind: "error",
      error: COVERED_MESSAGE,
    });
  });

  it("reuses an operational wrapper whose identity matches the suggestion", async () => {
    const title = identityBuilder.serializeReplaceIdentity(
      identityBuilder.buildReplaceIdentity(suggestion)
    );
    const { range } = makeAnchor({
      tag: identityBuilder.buildOperationalWrapperTag(suggestion),
      title,
    });

    const result = await resolver.resolveOperationalWrapper(CONTEXT, range);

    expect(result).toMatchObject({ kind: "success", created: false });
  });

  it("fails closed when a matching wrapper cannot expose its range", async () => {
    const title = identityBuilder.serializeReplaceIdentity(
      identityBuilder.buildReplaceIdentity(suggestion)
    );
    const { range } = makeAnchor({
      tag: identityBuilder.buildOperationalWrapperTag(suggestion),
      title,
      withRange: false,
    });

    await expect(resolver.resolveOperationalWrapper(CONTEXT, range)).resolves.toEqual({
      kind: "error",
      error: COVERED_MESSAGE,
    });
  });
});
