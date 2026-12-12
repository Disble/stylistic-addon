import path from "node:path";
import {
  pathExists,
  readDirectory,
  relativePath,
  reportErrors,
  rootDirectory,
} from "./lib/sourceFiles.mjs";

/** Taskpane source folder that owns the React components. */
const taskpaneDirectory = path.join(rootDirectory, "src", "taskpane");
/** Folder whose children must each be a PascalCase component folder. */
const componentsDirectory = path.join(taskpaneDirectory, "components");
/** Files allowed directly at the components root (the barrel only). */
const allowedRootFiles = new Set(["index.ts"]);
/** Role suffixes a supporting file inside a component folder may carry. */
const allowedSupportingFileSuffixes = [
  ".types.ts",
  ".styles.ts",
  ".hooks.ts",
  ".constants.ts",
  ".helpers.ts",
  ".schema.ts",
];

/** Validates the strict PascalCase component folder contract. */
function isPascalCase(name) {
  return /^[A-Z][A-Za-z0-9]*$/.test(name);
}

/** Ensures root-level component files do not bypass the folder anatomy. */
function validateComponentsRoot(entries, errors) {
  for (const entry of entries) {
    if (!entry.isFile()) {
      continue;
    }

    if (allowedRootFiles.has(entry.name)) {
      continue;
    }

    errors.push(
      `${relativePath(path.join(componentsDirectory, entry.name))}: React components must live in their own PascalCase folder; flat component files are forbidden.`
    );
  }
}

/** Validates that a component folder contains only approved anatomy files. */
function validateAllowedComponentFile(componentName, fileName, componentDirectory, errors) {
  const allowedFiles = new Set([
    "index.ts",
    `${componentName}.tsx`,
    `${componentName}.types.ts`,
    `${componentName}.styles.ts`,
    `${componentName}.hooks.ts`,
    `${componentName}.constants.ts`,
    `${componentName}.helpers.ts`,
    `${componentName}.schema.ts`,
  ]);

  if (allowedFiles.has(fileName)) {
    return;
  }

  errors.push(
    `${relativePath(path.join(componentDirectory, fileName))}: unsupported component anatomy file. Use ${componentName}.tsx, ${componentName}.types.ts, optional styles/hooks/constants/helpers/schema, index.ts, or __tests__/.`
  );
}

/** Validates the required minimum anatomy for one component directory. */
async function validateRequiredFiles(componentName, componentDirectory, errors) {
  const requiredFiles = ["index.ts", `${componentName}.tsx`, `${componentName}.types.ts`];

  for (const fileName of requiredFiles) {
    const filePath = path.join(componentDirectory, fileName);
    if (!(await pathExists(filePath))) {
      errors.push(
        `${relativePath(componentDirectory)}: missing required React component file ${fileName}.`
      );
    }
  }
}

/** Validates one PascalCase component folder and its strict anatomy. */
async function validateComponentDirectory(entry, errors) {
  const componentName = entry.name;
  const componentDirectory = path.join(componentsDirectory, componentName);

  if (!isPascalCase(componentName)) {
    errors.push(
      `${relativePath(componentDirectory)}: component directories must use PascalCase and match their component name.`
    );
    return;
  }

  const entries = await readDirectory(componentDirectory);

  for (const child of entries) {
    if (child.isDirectory()) {
      if (child.name !== "__tests__") {
        errors.push(
          `${relativePath(path.join(componentDirectory, child.name))}: only __tests__/ is allowed as a nested directory inside a component folder.`
        );
      }
      continue;
    }

    if (!child.isFile()) {
      continue;
    }

    validateAllowedComponentFile(componentName, child.name, componentDirectory, errors);

    const isSupportingFile = allowedSupportingFileSuffixes.some((suffix) =>
      child.name.endsWith(suffix)
    );
    if (isSupportingFile && !child.name.startsWith(`${componentName}.`)) {
      errors.push(
        `${relativePath(path.join(componentDirectory, child.name))}: supporting files must share the component basename ${componentName}.`
      );
    }
  }

  await validateRequiredFiles(componentName, componentDirectory, errors);
}

/** Runs strict component-structure checks designed for LLM-authored React code. */
async function main() {
  if (!(await pathExists(componentsDirectory))) {
    console.log(
      "No src/taskpane/components directory found; skipping React component rails check."
    );
    return;
  }

  const entries = await readDirectory(componentsDirectory);
  const errors = [];

  validateComponentsRoot(entries, errors);

  for (const entry of entries) {
    if (entry.isDirectory()) {
      await validateComponentDirectory(entry, errors);
    }
  }

  if (reportErrors("React component rails check failed", errors)) {
    return;
  }

  console.log("React component rails check passed.");
}

await main();
