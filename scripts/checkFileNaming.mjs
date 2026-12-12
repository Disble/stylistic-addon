import path from "node:path";
import {
  collectSourceFiles,
  pathExists,
  reportErrors,
  rootDirectory,
  sourceDirectory,
} from "./lib/sourceFiles.mjs";

/** Layer folders whose files must follow the naming rules. */
const managedRoots = [
  path.join(sourceDirectory, "domain"),
  path.join(sourceDirectory, "adapters"),
  path.join(sourceDirectory, "infrastructure"),
];
/** File extensions the check analyses. */
const supportedExtensions = [".ts", ".tsx", ".js", ".mjs", ".cjs"];

/** Role files a test may name after its base, as in `X.helpers.test.ts`. */
const TEST_ROLE_SEGMENTS = new Set(["types", "constants", "helpers", "schema", "styles", "hooks"]);

/** Suffixes that mark a test file. */
const TEST_SUFFIX_SEGMENTS = new Set(["test", "spec"]);

/**
 * Known OOP suffixes required for files and module folders inside src/adapters/.
 * Every non-test file, and every folder that holds a barrel, must end with one of these
 * (after stripping a leading "Mock" prefix).
 */
const knownAdapterSuffixes = new Set([
  "Adapter",
  "Decorator",
  "Command",
  "Builder",
  "Cleanup",
  "Factory",
  "Inspector",
  "Locator",
  "Observer",
  "Parser",
  "Resolver",
  "Executor",
  "Machine",
  "Events",
  "Context",
  "Orchestrator",
]);

/** Returns true when the file sits under one of the managed layer folders. */
function isManagedFile(filePath) {
  return managedRoots.some((root) => filePath.startsWith(`${root}${path.sep}`));
}

/** Returns true when the file is an index.ts barrel, which is valid wherever it sits. */
function isBarrel(filePath) {
  return path.basename(filePath) === "index.ts";
}

/**
 * Checks the folder that holds a barrel. The folder name carries the suffix,
 * except for the layer folder itself (for example src/adapters/index.ts).
 */
function validateBarrelFolder(filePath, layerFolder, suffixes) {
  const folderName = path.basename(path.dirname(filePath));
  if (folderName === layerFolder || isTestHelperFile(folderName)) {
    return undefined;
  }

  const nameWithoutMock = folderName.startsWith("Mock") ? folderName.slice(4) : folderName;
  if (suffixes.some((suffix) => nameWithoutMock.endsWith(suffix))) {
    return undefined;
  }

  return createRuleError(
    filePath,
    `the folder holding this barrel must end with one of: ${suffixes.join(", ")}. Found: ${folderName}`
  );
}

/** Returns true when the file sits under a folder named handlers. */
function isInHandlersDirectory(filePath) {
  return filePath.split(path.sep).includes("handlers");
}

/** Returns true when the file sits under src/adapters. */
function isInAdaptersRoot(filePath) {
  return filePath.startsWith(`${path.join(sourceDirectory, "adapters")}${path.sep}`);
}

/** Splits a file name into its source extension and stem, or null when unsupported. */
function stripSourceExtension(fileName) {
  const extension = supportedExtensions.find((candidate) => fileName.endsWith(candidate));

  if (!extension) {
    return null;
  }

  return {
    extension,
    stem: fileName.slice(0, -extension.length),
  };
}

/** Returns true when the stem marks a test or spec file. */
function isTestFile(stem) {
  return stem.endsWith(".test") || stem.endsWith(".spec");
}

/** Returns true when the stem marks a test helper file. */
function isTestHelperFile(stem) {
  return stem.endsWith("TestHelper") || stem.includes("TestHelper.");
}

/** Formats a rule violation with the repository-relative file path. */
function createRuleError(filePath, message) {
  return `${path.relative(rootDirectory, filePath)}: ${message}`;
}

/** Returns true when a file name has more than one role suffix after the base name. */
function hasTooManySegments(parts) {
  if (
    parts.length === 3 &&
    TEST_ROLE_SEGMENTS.has(parts[1]) &&
    TEST_SUFFIX_SEGMENTS.has(parts[2])
  ) {
    return false;
  }
  return parts.length > 2;
}

/** Returns the adapter base name without a leading Mock prefix. */
function resolveAdapterBaseName(parts) {
  const baseName = parts[0];
  return baseName.startsWith("Mock") ? baseName.slice(4) : baseName;
}

/** Returns true when a name ends with a known adapter architectural suffix. */
function hasKnownAdapterSuffix(baseName) {
  return [...knownAdapterSuffixes].some((suffix) => baseName.endsWith(suffix));
}

/** Rejects file names with more than one dot-separated role suffix. */
function validateSegmentCountRule(filePath, parts) {
  if (!hasTooManySegments(parts)) {
    return undefined;
  }

  return createRuleError(
    filePath,
    "too many dot-separated segments; use at most one role suffix (.test, .spec) after the base class name."
  );
}

/** Requires files under handlers/ to end with Handler; a barrel is checked through its folder name. */
function validateHandlerSuffixRule(filePath, parts) {
  if (!isInHandlersDirectory(filePath)) {
    return undefined;
  }

  if (isBarrel(filePath)) {
    return validateBarrelFolder(filePath, "handlers", ["Handler"]);
  }

  if (parts[0].endsWith("Handler")) {
    return undefined;
  }

  return createRuleError(
    filePath,
    "files inside a handlers/ directory must end with Handler (e.g. ReadTextHandler.ts)."
  );
}

/** Requires adapter files to end with a known suffix; a barrel is checked through its folder name. */
function validateAdapterSuffixRule(filePath, parts) {
  if (!isInAdaptersRoot(filePath)) {
    return undefined;
  }

  if (isBarrel(filePath)) {
    return validateBarrelFolder(filePath, "adapters", [...knownAdapterSuffixes]);
  }

  const baseName = parts[0];
  const nameWithoutMock = resolveAdapterBaseName(parts);
  if (hasKnownAdapterSuffix(nameWithoutMock)) {
    return undefined;
  }

  return createRuleError(
    filePath,
    `adapter files must end with a known architectural suffix (Adapter, Decorator, Command, Builder, Cleanup, Factory, Inspector, Locator, Observer, Parser, Resolver, Executor, Machine, Events, Context, Orchestrator). Found: ${baseName}`
  );
}

/** Runs every naming rule against one managed file and returns the first violation. */
function validateManagedFile(filePath) {
  const parsed = stripSourceExtension(path.basename(filePath));
  if (!parsed) {
    return undefined;
  }

  const { stem } = parsed;
  const parts = stem.split(".");
  const segmentCountError = validateSegmentCountRule(filePath, parts);
  if (segmentCountError) {
    return segmentCountError;
  }

  if (isTestFile(stem) || isTestHelperFile(stem)) {
    return undefined;
  }

  const handlerError = validateHandlerSuffixRule(filePath, parts);
  if (handlerError) {
    return handlerError;
  }

  return validateAdapterSuffixRule(filePath, parts);
}

/** Scans the managed layers and reports every naming violation. */
async function main() {
  if (!(await pathExists(sourceDirectory))) {
    console.log("No src directory found; skipping file naming check.");
    return;
  }

  const files = await collectSourceFiles(sourceDirectory, supportedExtensions);
  const errors = [];

  for (const filePath of files) {
    if (!isManagedFile(filePath)) {
      continue;
    }

    const validationError = validateManagedFile(filePath);
    if (validationError) {
      errors.push(validationError);
    }
  }

  if (reportErrors("File naming check failed", errors)) {
    return;
  }

  console.log(`File naming check passed for ${files.length} source files.`);
}

await main();
