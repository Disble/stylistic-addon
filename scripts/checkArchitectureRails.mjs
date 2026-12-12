import { readFile } from "node:fs/promises";
import {
  collectSourceFiles,
  pathExists,
  relativePath,
  reportErrors,
  sourceDirectory,
} from "./lib/sourceFiles.mjs";

/** File extensions the rails analyse. */
const sourceExtensions = [".ts", ".tsx"];
/** Layers that must never touch the Word global. */
const wordGlobalForbiddenRoots = ["src/domain/", "src/infrastructure/", "src/taskpane/"];

/** Matches test files excluded from architecture rails to preserve test doubles and harness setup. */
function isExcludedTestFile(relativeFilePath) {
  return (
    relativeFilePath.endsWith(".test.ts") ||
    relativeFilePath.endsWith(".test.tsx") ||
    relativeFilePath.endsWith(".spec.ts") ||
    relativeFilePath.endsWith(".spec.tsx") ||
    relativeFilePath.endsWith("TestHelper.ts")
  );
}

/** Returns whether a path starts with one of the configured repository-relative prefixes. */
function startsWithAny(relativeFilePath, prefixes) {
  return prefixes.some((prefix) => relativeFilePath.startsWith(prefix));
}

/** Removes comments and string bodies enough for rails checks to avoid documentation false positives. */
function stripCommentsAndStrings(content) {
  let sanitized = "";
  let index = 0;

  while (index < content.length) {
    const current = content[index];
    const next = content[index + 1];

    if (isBlockCommentStart(current, next)) {
      index = skipBlockComment(content, index);
      continue;
    }

    if (isLineCommentStart(current, next)) {
      index = skipLineComment(content, index);
      continue;
    }

    if (isQuoteCharacter(current)) {
      sanitized += current.repeat(2);
      index = skipQuotedString(content, index + 1, current);
      continue;
    }

    sanitized += current;
    index += 1;
  }

  return sanitized;
}

/** Returns true when the current two characters start a block comment. */
function isBlockCommentStart(current, next) {
  return current === "/" && next === "*";
}

/** Returns true when the current two characters start a line comment. */
function isLineCommentStart(current, next) {
  return current === "/" && next === "/";
}

/** Returns true when the current character starts a quoted string/template literal. */
function isQuoteCharacter(current) {
  return current === '"' || current === "'" || current === "`";
}

/** Advances the cursor past a block comment and its closing marker when present. */
function skipBlockComment(content, startIndex) {
  let index = startIndex + 2;
  while (index < content.length && !isBlockCommentEnd(content[index], content[index + 1])) {
    index += 1;
  }
  return Math.min(index + 2, content.length);
}

/** Returns true when the current two characters close a block comment. */
function isBlockCommentEnd(current, next) {
  return current === "*" && next === "/";
}

/** Advances the cursor past a line comment while preserving the newline for later processing. */
function skipLineComment(content, startIndex) {
  let index = startIndex + 2;
  while (index < content.length && content[index] !== "\n") {
    index += 1;
  }
  return index;
}

/** Advances the cursor past a quoted string or template literal, respecting escapes. */
function skipQuotedString(content, startIndex, quote) {
  let index = startIndex;

  while (index < content.length) {
    const char = content[index];
    if (char === "\\") {
      index += 2;
      continue;
    }

    index += 1;
    if (char === quote) {
      break;
    }
  }

  return index;
}

/** Extracts static import module specifiers from source content. */
function extractImportSpecifiers(content) {
  const specifiers = [];

  for (const rawLine of content.split(/\r?\n/u)) {
    const line = rawLine.trim();
    if (!line.startsWith("import ")) {
      continue;
    }

    const fromIndex = line.lastIndexOf(" from ");
    if (fromIndex >= 0) {
      const specifier = readQuotedSpecifier(line.slice(fromIndex + 6));
      if (specifier) {
        specifiers.push(specifier);
      }
      continue;
    }

    const sideEffectSpecifier = readQuotedSpecifier(line.slice("import ".length));
    if (sideEffectSpecifier) {
      specifiers.push(sideEffectSpecifier);
    }
  }

  return specifiers;
}

/** Reads one quoted module specifier from the start of an import tail. */
function readQuotedSpecifier(fragment) {
  const trimmed = fragment.trim();
  const quote = trimmed[0];
  if (quote !== '"' && quote !== "'") {
    return null;
  }

  let specifier = "";
  for (let index = 1; index < trimmed.length; index += 1) {
    const current = trimmed[index];
    if (current === "\\") {
      const escaped = trimmed[index + 1];
      if (escaped === undefined) {
        break;
      }
      specifier += escaped;
      index += 1;
      continue;
    }

    if (current === quote) {
      return specifier;
    }

    specifier += current;
  }

  return null;
}

/** Returns true when an import path targets adapters from inside domain. */
function isDomainAdapterImport(specifier) {
  return /^\.\.\/(?:\.\.\/)*adapters(?:\/|$)/.test(specifier);
}

/** Returns true when a forbidden concrete text-search import appears in an adapter file. */
function isForbiddenAdapterTextSearchImport(specifier) {
  return hasModuleSegment(specifier, "WordTextLocatorAdapter");
}

/**
 * Returns true when a slash-separated path or specifier has the module name as a segment,
 * with or without a source extension, so flat files and module folders both match.
 */
function hasModuleSegment(value, moduleName) {
  return value.split("/").some((part) => part.replace(/\.(?:ts|tsx|mjs|js)$/u, "") === moduleName);
}

/** Returns true when the file belongs to one of the two modules allowed to use the concrete locator. */
function isLocatorOwnerFile(relativeFilePath) {
  return (
    hasModuleSegment(relativeFilePath, "WordTextLocatorAdapter") ||
    hasModuleSegment(relativeFilePath, "WordTextLocatorContext")
  );
}

/** Returns true when taskpane imports text-search internals instead of a port/workflow surface. */
function isForbiddenTaskpaneTextSearchImport(specifier) {
  return /^\.\.\/(?:\.\.\/)*adapters\/word\/(?:WordTextLocatorAdapter|resolution)(?:\/|$)/.test(
    specifier
  );
}

/** Adds diagnostics for import-based architecture violations. */
function validateImports(relativeFilePath, content, errors) {
  const specifiers = extractImportSpecifiers(content);

  for (const specifier of specifiers) {
    if (relativeFilePath.startsWith("src/domain/") && isDomainAdapterImport(specifier)) {
      errors.push(
        `${relativeFilePath}: domain layer must not import from adapters. Depend on ports instead (${specifier}).`
      );
    }

    if (
      relativeFilePath.startsWith("src/adapters/word/") &&
      !isLocatorOwnerFile(relativeFilePath) &&
      isForbiddenAdapterTextSearchImport(specifier)
    ) {
      errors.push(
        `${relativeFilePath}: concrete text-search implementations must not be imported here. Depend on an authorized locator port or orchestrator instead (${specifier}).`
      );
    }

    if (
      (relativeFilePath.startsWith("src/domain/") ||
        relativeFilePath.startsWith("src/taskpane/")) &&
      isForbiddenTaskpaneTextSearchImport(specifier)
    ) {
      errors.push(
        `${relativeFilePath}: taskpane/domain layers must not import text-search internals directly (${specifier}).`
      );
    }
  }
}

/** Adds diagnostics for direct Word global execution outside the Word adapter boundary. */
function validateWordGlobal(relativeFilePath, executableContent, errors) {
  if (!startsWithAny(relativeFilePath, wordGlobalForbiddenRoots)) {
    return;
  }

  const wordCallPattern = /\bWord\s*\.\s*([A-Za-z_$][\w$]*)\s*\(/g;
  for (const match of executableContent.matchAll(wordCallPattern)) {
    errors.push(
      `${relativeFilePath}: Word global call Word.${match[1]}(...) is forbidden outside src/adapters/word/. Use IDocumentPort instead.`
    );
  }
}

/** Validates one source file against architecture rails previously enforced by Biome GritQL. */
async function validateFile(filePath, errors) {
  const relativeFilePath = relativePath(filePath);
  if (isExcludedTestFile(relativeFilePath)) {
    return;
  }

  const content = await readFile(filePath, "utf8");
  const executableContent = stripCommentsAndStrings(content);

  validateImports(relativeFilePath, content, errors);
  validateWordGlobal(relativeFilePath, executableContent, errors);
}

/** Runs deterministic architecture rails independent from formatter choice. */
async function main() {
  if (!(await pathExists(sourceDirectory))) {
    console.log("No src directory found; skipping architecture rails check.");
    return;
  }

  const files = await collectSourceFiles(sourceDirectory, sourceExtensions);
  const errors = [];
  await Promise.all(files.map((filePath) => validateFile(filePath, errors)));

  if (reportErrors("Architecture rails check failed", errors)) {
    return;
  }

  console.log(`Architecture rails check passed for ${files.length} source files.`);
}

await main();
