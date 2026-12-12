import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  ANALYSIS_PROFILE_STORAGE_KEY,
  APPLY_FAILURE_REPORTING_STORAGE_KEY,
  WORD_COMMENTS_STORAGE_KEY,
} from "../../../infrastructure/config";
import { OfficeUserPreferencesAdapter } from "../OfficeUserPreferencesAdapter";

/** Stand-in for the `OfficeRuntime.storage` key-value API. */
type StorageMock = {
  getItem: ReturnType<typeof vi.fn>;
  setItem: ReturnType<typeof vi.fn>;
  removeItem: ReturnType<typeof vi.fn>;
};

/** Installs, or removes when undefined, the `OfficeRuntime` global the adapter reads. */
function installOfficeRuntime(storage: StorageMock | undefined): void {
  (globalThis as unknown as { OfficeRuntime?: { storage?: StorageMock } }).OfficeRuntime = storage
    ? { storage }
    : undefined;
}

/** Creates a storage stand-in whose methods are vitest stubs. */
function makeStorageMock(): StorageMock {
  return {
    getItem: vi.fn(),
    setItem: vi.fn(),
    removeItem: vi.fn(),
  };
}

describe("OfficeUserPreferencesAdapter.getAnalysisProfile", () => {
  let storage: StorageMock;

  beforeEach(() => {
    storage = makeStorageMock();
    installOfficeRuntime(storage);
  });

  afterEach(() => {
    installOfficeRuntime(undefined);
  });

  it("returns undefined when storage has no value", async () => {
    storage.getItem.mockResolvedValueOnce(null);
    const adapter = new OfficeUserPreferencesAdapter();

    await expect(adapter.getAnalysisProfile()).resolves.toBeUndefined();
    expect(storage.getItem).toHaveBeenCalledWith(ANALYSIS_PROFILE_STORAGE_KEY);
  });

  it("returns the stored profile when present", async () => {
    storage.getItem.mockResolvedValueOnce("ensayo-academico");
    const adapter = new OfficeUserPreferencesAdapter();

    await expect(adapter.getAnalysisProfile()).resolves.toBe("ensayo-academico");
  });

  it("returns undefined when the stored value is an empty string", async () => {
    storage.getItem.mockResolvedValueOnce("");
    const adapter = new OfficeUserPreferencesAdapter();

    await expect(adapter.getAnalysisProfile()).resolves.toBeUndefined();
  });

  it("returns undefined when the stored value is not a string", async () => {
    storage.getItem.mockResolvedValueOnce(42);
    const adapter = new OfficeUserPreferencesAdapter();

    await expect(adapter.getAnalysisProfile()).resolves.toBeUndefined();
  });
});

describe("OfficeUserPreferencesAdapter.setAnalysisProfile", () => {
  let storage: StorageMock;

  beforeEach(() => {
    storage = makeStorageMock();
    installOfficeRuntime(storage);
  });

  afterEach(() => {
    installOfficeRuntime(undefined);
  });

  it("persists the value under the analysis-profile storage key", async () => {
    storage.setItem.mockResolvedValueOnce(undefined);
    const adapter = new OfficeUserPreferencesAdapter();

    await adapter.setAnalysisProfile("periodismo-cultural");

    expect(storage.setItem).toHaveBeenCalledWith(
      ANALYSIS_PROFILE_STORAGE_KEY,
      "periodismo-cultural"
    );
  });
});

describe("OfficeUserPreferencesAdapter apply-failure reporting", () => {
  let storage: StorageMock;

  beforeEach(() => {
    storage = makeStorageMock();
    installOfficeRuntime(storage);
  });

  afterEach(() => {
    installOfficeRuntime(undefined);
  });

  it("returns undefined when the user never chose", async () => {
    storage.getItem.mockResolvedValueOnce(null);

    await expect(new OfficeUserPreferencesAdapter().getApplyFailureReporting()).resolves.toBe(
      undefined
    );
    expect(storage.getItem).toHaveBeenCalledWith(APPLY_FAILURE_REPORTING_STORAGE_KEY);
  });

  it("reads the stored on and off values", async () => {
    storage.getItem.mockResolvedValueOnce("on").mockResolvedValueOnce("off");
    const adapter = new OfficeUserPreferencesAdapter();

    await expect(adapter.getApplyFailureReporting()).resolves.toBe(true);
    await expect(adapter.getApplyFailureReporting()).resolves.toBe(false);
  });

  it("returns undefined for a stored value it does not know", async () => {
    storage.getItem.mockResolvedValueOnce("yes");

    await expect(new OfficeUserPreferencesAdapter().getApplyFailureReporting()).resolves.toBe(
      undefined
    );
  });

  it("persists the choice as on or off under its own key", async () => {
    storage.setItem.mockResolvedValue(undefined);
    const adapter = new OfficeUserPreferencesAdapter();

    await adapter.setApplyFailureReporting(false);
    await adapter.setApplyFailureReporting(true);

    expect(storage.setItem).toHaveBeenNthCalledWith(1, APPLY_FAILURE_REPORTING_STORAGE_KEY, "off");
    expect(storage.setItem).toHaveBeenNthCalledWith(2, APPLY_FAILURE_REPORTING_STORAGE_KEY, "on");
  });
});

describe("OfficeUserPreferencesAdapter Word comments", () => {
  let storage: StorageMock;

  beforeEach(() => {
    storage = makeStorageMock();
    installOfficeRuntime(storage);
  });

  afterEach(() => {
    installOfficeRuntime(undefined);
  });

  it("returns undefined when the user never chose", async () => {
    storage.getItem.mockResolvedValueOnce(null);

    await expect(new OfficeUserPreferencesAdapter().getWordComments()).resolves.toBe(undefined);
    expect(storage.getItem).toHaveBeenCalledWith(WORD_COMMENTS_STORAGE_KEY);
  });

  it("reads the stored on and off values, and ignores one it does not know", async () => {
    storage.getItem
      .mockResolvedValueOnce("on")
      .mockResolvedValueOnce("off")
      .mockResolvedValueOnce("yes");
    const adapter = new OfficeUserPreferencesAdapter();

    await expect(adapter.getWordComments()).resolves.toBe(true);
    await expect(adapter.getWordComments()).resolves.toBe(false);
    await expect(adapter.getWordComments()).resolves.toBe(undefined);
  });

  it("persists the choice as on or off under its own key", async () => {
    storage.setItem.mockResolvedValue(undefined);
    const adapter = new OfficeUserPreferencesAdapter();

    await adapter.setWordComments(false);
    await adapter.setWordComments(true);

    expect(storage.setItem).toHaveBeenNthCalledWith(1, WORD_COMMENTS_STORAGE_KEY, "off");
    expect(storage.setItem).toHaveBeenNthCalledWith(2, WORD_COMMENTS_STORAGE_KEY, "on");
  });
});

describe("OfficeUserPreferencesAdapter — host without OfficeRuntime", () => {
  beforeEach(() => {
    installOfficeRuntime(undefined);
  });

  afterEach(() => {
    installOfficeRuntime(undefined);
  });

  it("throws when reading from a host without OfficeRuntime.storage", async () => {
    const adapter = new OfficeUserPreferencesAdapter();
    await expect(adapter.getAnalysisProfile()).rejects.toThrow();
  });

  it("throws when writing to a host without OfficeRuntime.storage", async () => {
    const adapter = new OfficeUserPreferencesAdapter();
    await expect(adapter.setAnalysisProfile("general")).rejects.toThrow();
  });
});
