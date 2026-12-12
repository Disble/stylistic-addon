import { vi } from "vitest";

import { installWordWithContext } from "../../__tests__/WordAdapterTestHelper";

/** Custom XML part as the fake store keeps it. */
interface StoredPart {
  id: string;
  namespaceUri: string;
  xml: string;
}

/**
 * Strict fake of Word's custom XML parts: collection items and `getXml()`
 * values exist only after `sync()`, and queued writes apply only on `sync()`,
 * as in the host.
 */
export function installCustomXmlStore(initial: StoredPart[] = []) {
  const parts: StoredPart[] = initial.map((part) => ({ ...part }));
  const queue: Array<() => void> = [];
  const afterSync: Array<() => void> = [];
  let nextId = parts.length + 1;

  const partProxy = (stored: StoredPart) => ({
    id: stored.id,
    getXml: () => {
      const result: { value?: string } = {};
      Object.defineProperty(result, "value", {
        get: () => {
          throw new Error("getXml value read before sync");
        },
        configurable: true,
      });
      afterSync.push(() => Object.defineProperty(result, "value", { value: stored.xml }));
      return result;
    },
    setXml: (xml: string) => queue.push(() => (stored.xml = xml)),
    delete: () =>
      queue.push(() => {
        const index = parts.indexOf(stored);
        if (index >= 0) {
          parts.splice(index, 1);
        }
      }),
  });

  const context = {
    document: {
      customXmlParts: {
        getByNamespace: (namespaceUri: string) => {
          const scoped: { items?: unknown[]; load: ReturnType<typeof vi.fn> } = { load: vi.fn() };
          Object.defineProperty(scoped, "items", {
            get: () => {
              throw new Error("items read before sync");
            },
            configurable: true,
          });
          afterSync.push(() =>
            Object.defineProperty(scoped, "items", {
              value: parts.filter((part) => part.namespaceUri === namespaceUri).map(partProxy),
            })
          );
          return scoped;
        },
        add: (xml: string) => {
          const namespaceUri = /xmlns="([^"]+)"/.exec(xml)?.[1] ?? "";
          queue.push(() => parts.push({ id: `part-${nextId++}`, namespaceUri, xml }));
        },
      },
    },
    sync: vi.fn(async () => {
      queue.splice(0).forEach((apply) => apply());
      afterSync.splice(0).forEach((resolve) => resolve());
    }),
  };

  installWordWithContext(context);
  return { parts, context };
}
