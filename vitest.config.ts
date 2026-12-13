import { defineConfig } from "vitest/config";
// dharness:coverage-tiers-import begin — rewritten by `dharness sync`; edits here are lost.
import { fileURLToPath } from "node:url";
import { withCoverageTiers } from "./.dharness/coverage-tiers.mjs";
// dharness:coverage-tiers-import end

// dharness:coverage-tiers-export begin — rewritten by `dharness sync`; edits here are lost.
export default withCoverageTiers(
  // dharness:coverage-tiers-input begin — the exported value below is dharness's input and is copied verbatim; the regions around it are rewritten by `dharness sync`.
  defineConfig({
    test: {
      globals: true,
      environment: "node",
      // The pre-commit hook runs the coverage gate beside lint, typecheck and dharness; the taskpane
      // integration tests import the whole pane cold and outlast 30 s there while passing alone.
      testTimeout: 60000,
      include: ["src/**/*.test.ts", "scripts/**/*.test.mjs"],
      exclude: ["node_modules", "dist", "src/commands/**"],
      coverage: {
        provider: "v8",
        include: ["src/**/*.ts"],
        exclude: ["src/commands/**", "src/**/*.test.ts"],
      },
    },
  }),
  // dharness:coverage-tiers-input end
  { repositoryRoot: fileURLToPath(new URL(".", import.meta.url)), sourceRoot: "." }
);
// dharness:coverage-tiers-export end
