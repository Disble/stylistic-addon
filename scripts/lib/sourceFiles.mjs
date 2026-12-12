import { readdir, stat } from "node:fs/promises";
import path from "node:path";

/** Repository root the checks run against; it is the current working directory. */
export const rootDirectory = process.cwd();

/** Source folder scanned by the checks. */
export const sourceDirectory = path.join(rootDirectory, "src");

/**
 * Returns true when a filesystem path exists.
 * @param {string} filePath Absolute path to probe.
 * @returns {Promise<boolean>} Whether the path can be stat-ed.
 */
export async function pathExists(filePath) {
  try {
    await stat(filePath);
    return true;
  } catch {
    return false;
  }
}

/**
 * Converts an absolute path into a repository-relative path with POSIX separators.
 * @param {string} filePath Absolute path inside the repository.
 * @returns {string} Stable path for diagnostics.
 */
export function relativePath(filePath) {
  return path.relative(rootDirectory, filePath).replace(/\\/g, "/");
}

/**
 * Reads a directory and returns an empty list when it does not exist.
 * @param {string} directory Absolute directory path.
 * @returns {Promise<import("node:fs").Dirent[]>} Directory entries, or none.
 */
export async function readDirectory(directory) {
  try {
    return await readdir(directory, { withFileTypes: true });
  } catch {
    return [];
  }
}

/**
 * Recursively collects source files (declaration files excluded) under a directory.
 * @param {string} directory Absolute directory to walk.
 * @param {string[]} extensions File extensions to keep, for example [".ts", ".tsx"].
 * @returns {Promise<string[]>} Absolute paths of the matching files.
 */
export async function collectSourceFiles(directory, extensions) {
  const files = [];

  for (const entry of await readDirectory(directory)) {
    const entryPath = path.join(directory, entry.name);

    if (entry.isDirectory()) {
      files.push(...(await collectSourceFiles(entryPath, extensions)));
    } else if (
      entry.isFile() &&
      !entry.name.endsWith(".d.ts") &&
      extensions.some((extension) => entry.name.endsWith(extension))
    ) {
      files.push(entryPath);
    }
  }

  return files;
}

/**
 * Prints the failure report of a check and flags the process as failed when there are errors.
 * @param {string} title Heading printed before the error list.
 * @param {string[]} errors Violations found by the check.
 * @returns {boolean} True when errors were reported, so the caller can stop.
 */
export function reportErrors(title, errors) {
  if (errors.length === 0) {
    return false;
  }

  console.error(`${title}:\n`);
  for (const error of errors) {
    console.error(`- ${error}`);
  }
  process.exitCode = 1;
  return true;
}
