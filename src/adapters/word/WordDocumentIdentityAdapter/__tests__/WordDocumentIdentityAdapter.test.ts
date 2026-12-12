import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { DOCUMENT_UUID_SETTINGS_KEY } from "../../../../infrastructure/config";
import { installOfficeDocumentSettings } from "../../__tests__/WordAdapterTestHelper";
import { WordDocumentIdentityAdapter } from "../WordDocumentIdentityAdapter";

describe("WordDocumentIdentityAdapter", () => {
  let adapter: WordDocumentIdentityAdapter;

  beforeEach(() => {
    adapter = new WordDocumentIdentityAdapter();
  });

  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("returns the persisted UUID when the document already has one", async () => {
    const existingUuid = "11111111-1111-4111-8111-111111111111";
    const office = installOfficeDocumentSettings({ existingValue: existingUuid });

    await expect(adapter.getDocumentUuid()).resolves.toBe(existingUuid);

    expect(office.get).toHaveBeenCalledWith(DOCUMENT_UUID_SETTINGS_KEY);
    expect(office.set).not.toHaveBeenCalled();
    expect(office.saveAsync).not.toHaveBeenCalled();
  });

  it("creates and persists a UUID when the document does not have one", async () => {
    installOfficeDocumentSettings();
    const randomUuidSpy = vi
      .spyOn(globalThis.crypto, "randomUUID")
      .mockReturnValue("22222222-2222-4222-8222-222222222222");

    await expect(adapter.getDocumentUuid()).resolves.toBe("22222222-2222-4222-8222-222222222222");

    randomUuidSpy.mockRestore();
  });

  it("replaces invalid persisted values with a new UUID", async () => {
    const office = installOfficeDocumentSettings({ existingValue: "not-a-uuid" });
    const randomUuidSpy = vi
      .spyOn(globalThis.crypto, "randomUUID")
      .mockReturnValue("33333333-3333-4333-8333-333333333333");

    await expect(adapter.getDocumentUuid()).resolves.toBe("33333333-3333-4333-8333-333333333333");

    expect(office.set).toHaveBeenCalledWith(
      DOCUMENT_UUID_SETTINGS_KEY,
      "33333333-3333-4333-8333-333333333333"
    );

    randomUuidSpy.mockRestore();
  });

  it("fails closed when Office document settings are unavailable", async () => {
    const officeGlobal = globalThis as unknown as { Office?: unknown };
    delete officeGlobal.Office;

    await expect(adapter.getDocumentUuid()).rejects.toThrow(
      "Tu versión de Office no soporta la identidad persistida de documento para Stylistic."
    );
  });

  describe("getDocumentTitle", () => {
    it.each([
      ["C:\\Users\\Ana\\Documents\\Chapter 3.docx", "Chapter 3"],
      ["/Users/ana/Documents/Chapter 3.docx", "Chapter 3"],
      ["https://contoso.sharepoint.com/Shared%20Documents/Chapter%203.docx?web=1", "Chapter 3"],
      ["https://d.docs.live.net/abc123/Chapter%203.DOCX#top", "Chapter 3"],
      ["C:\\Docs\\Notes.v2.docm", "Notes.v2"],
      ["C:\\Docs\\Old draft.doc", "Old draft"],
      ["C:\\Docs\\Issue #3.docx", "Issue #3"],
    ])("names %s as %s, without its extension", (url, title) => {
      installOfficeDocumentSettings({ url });

      expect(adapter.getDocumentTitle()).toBe(title);
    });

    it.each([
      ["an unsaved document", ""],
      [
        "a document whose url is not a Word file",
        "https://contoso.sharepoint.com/_layouts/15/Doc.aspx?id=1",
      ],
      ["a file named only by its extension", "C:\\Docs\\.docx"],
      [
        "a name with a broken percent escape",
        "https://contoso.sharepoint.com/Chapter%E0%A4%A.docx",
      ],
    ])("has no title for %s", (_case, url) => {
      installOfficeDocumentSettings({ url });

      expect(adapter.getDocumentTitle()).toBeUndefined();
    });

    it("has no title when the host exposes no document url", () => {
      installOfficeDocumentSettings();

      expect(adapter.getDocumentTitle()).toBeUndefined();
    });
  });

  it("surfaces persistence errors when settings.saveAsync fails", async () => {
    installOfficeDocumentSettings({ saveErrorMessage: "save failed" });
    const randomUuidSpy = vi
      .spyOn(globalThis.crypto, "randomUUID")
      .mockReturnValue("44444444-4444-4444-8444-444444444444");

    await expect(adapter.getDocumentUuid()).rejects.toThrow("save failed");

    randomUuidSpy.mockRestore();
  });

  it("falls back to a default message when the host reports a save failure without details", async () => {
    const office = installOfficeDocumentSettings();
    office.saveAsync.mockImplementation((callback) =>
      callback({ status: "failed" } as unknown as Office.AsyncResult<void>)
    );
    vi.spyOn(globalThis.crypto, "randomUUID").mockReturnValue(
      "55555555-5555-4555-8555-555555555555"
    );

    await expect(adapter.getDocumentUuid()).rejects.toThrow(
      "No se pudo persistir el documentUuid en la configuración del documento."
    );
  });

  describe("without crypto.randomUUID", () => {
    it("builds a v4 UUID from random bytes and persists it", async () => {
      const office = installOfficeDocumentSettings();
      vi.stubGlobal("crypto", {
        getRandomValues: (bytes: Uint8Array) => bytes.fill(0xff),
      });

      const uuid = await adapter.getDocumentUuid();

      expect(uuid).toBe("ffffffff-ffff-4fff-bfff-ffffffffffff");
      expect(office.set).toHaveBeenCalledWith(DOCUMENT_UUID_SETTINGS_KEY, uuid);
    });

    it("fails with a clear error when the host has no cryptographic API", async () => {
      const office = installOfficeDocumentSettings();
      vi.stubGlobal("crypto", undefined);

      await expect(adapter.getDocumentUuid()).rejects.toThrow(
        "No hay una API criptográfica disponible para generar documentUuid."
      );
      expect(office.set).not.toHaveBeenCalled();
    });
  });

  it("has no title when Office is not available", () => {
    const officeGlobal = globalThis as unknown as { Office?: unknown };
    delete officeGlobal.Office;

    expect(adapter.getDocumentTitle()).toBeUndefined();
  });
});
