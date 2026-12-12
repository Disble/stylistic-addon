import {
  URL_WITH_SCHEME_PATTERN,
  WORD_FILE_EXTENSION_PATTERN,
} from "./WordDocumentIdentityAdapter.constants";

/**
 * Derives the document's title from the location Word reports for it: its file
 * name without the extension ("Chapter 3.docx" is "Chapter 3"). A document that
 * was never saved, or a location that does not end in a Word file, has none.
 *
 * @param location - The document url or local path, when the host reports one.
 * @returns The title, or undefined when the document has none.
 */
export function toDocumentTitle(location: string | undefined): string | undefined {
  if (!location) {
    return undefined;
  }

  const fileName = readFileName(location);
  if (fileName === undefined || !WORD_FILE_EXTENSION_PATTERN.test(fileName)) {
    return undefined;
  }

  const title = fileName.replace(WORD_FILE_EXTENSION_PATTERN, "").trim();
  return title.length > 0 ? title : undefined;
}

/**
 * Reads the last segment of a local path or url, decoding it when it is a url.
 *
 * @param location - The url or local path.
 * @returns The file name, or undefined when a url's escapes are broken.
 */
function readFileName(location: string): string | undefined {
  const isUrl = URL_WITH_SCHEME_PATTERN.test(location);
  const path = isUrl ? location.split(/[?#]/, 1)[0] : location;
  const lastSegment = path.slice(Math.max(path.lastIndexOf("/"), path.lastIndexOf("\\")) + 1);

  if (!isUrl) {
    return lastSegment;
  }

  try {
    return decodeURIComponent(lastSegment);
  } catch {
    return undefined;
  }
}
