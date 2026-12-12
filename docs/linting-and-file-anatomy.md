# Linting and File Anatomy Guidelines

This document defines the project rules for ESLint-driven file anatomy. The goal
is to stop generated or hand-written code from accumulating unrelated concerns in
one file.

These rules deliberately avoid vague categories like “main file” or “architectural
file”. A rule is valid only when it can be detected mechanically by filename,
folder path, import, or AST shape.

## Guiding principle

When code contains a recognizable secondary concern, that concern must live in
its dedicated anatomy file.

| Detected concern | Detector | Required file |
| --- | --- | --- |
| types, interfaces, enums | `type`, `interface`, `enum` declarations | `*.types.ts` |
| Fluent UI/Griffel styles | `makeStyles(...)` | `*.styles.ts` |
| exported semantic constants | `export const SCREAMING_CASE` | `*.constants.ts` |
| pure exported helpers | exported non-hook helper functions | `*.helpers.ts` |
| schemas | schema declarations/exports | `*.schema.ts` |
| tests | `*.test.ts`, `*.test.tsx` | `__tests__/` of the owning folder under `src/` |
| test helpers and mocks | `*TestHelper.ts`, `*Mocks.ts` | `__tests__/` of the owning folder |

The enforcement model is content-first: if a new module role appears tomorrow,
the rules still hold because they target the mixed concern itself, not a brittle
taxonomy of possible file roles.

## React component anatomy

Every component under `src/taskpane/components/` uses a PascalCase folder and
basename-aligned anatomy files.

```txt
ComponentName/
├─ ComponentName.tsx
├─ ComponentName.types.ts
├─ ComponentName.styles.ts
├─ ComponentName.hooks.ts
├─ ComponentName.constants.ts
├─ ComponentName.helpers.ts
├─ ComponentName.schema.ts
├─ index.ts
└─ __tests__/
   └─ ComponentName.test.tsx
```

Required files:

- `ComponentName.tsx`
- `ComponentName.types.ts`
- `index.ts`

Optional files are added only when their concern exists. Do not create empty
anatomy files.

### Component file rules

`ComponentName.tsx` contains the presentational component only.

It must not declare or export:

- types, interfaces, or enums,
- `makeStyles(...)`,
- semantic constants,
- hooks,
- helpers,
- secondary React components.

It must not declare top-level constants or top-level helper functions either.
If a presentational component needs either of those concerns, extract them to
`ComponentName.constants.ts` or `ComponentName.helpers.ts`.

### Styles file rules

Any call to `makeStyles(...)` belongs in `ComponentName.styles.ts`.

```ts
// ComponentName.styles.ts
export const useComponentNameStyles = makeStyles({
  root: {},
});
```

No `makeStyles(...)` call should appear in `ComponentName.tsx`,
`ComponentName.hooks.ts`, or any other non-`.styles.ts` file.

### Hooks file rules

Component-owned hooks live in `ComponentName.hooks.ts`; the old
`useComponentName.ts` shape is deprecated and invalid in this repo.

```ts
// ComponentName.hooks.ts
export function useComponentName(): ComponentNameClasses {
  const styles = useComponentNameStyles();
  return { root: styles.root };
}
```

This keeps every component-owned file aligned to the component basename and gives
ESLint/check-file one deterministic folder contract to enforce.

`ComponentName.hooks.ts` must not declare or export:

- types, interfaces, or enums,
- semantic constants,
- non-hook helper functions.

If a helper does not start with `use`, it does not belong in the hooks file.
Move it to `ComponentName.helpers.ts`.

### Helpers file rules

`ComponentName.helpers.ts` is for pure exported helper functions only.

It must not declare or export:

- types, interfaces, or enums,
- semantic constants.

If helpers need named constants, extract them to `ComponentName.constants.ts` and
import them from there.

## General TypeScript anatomy

Outside React component folders, the same content-first rules apply, plus the
module-folder layout below.

### Module folder

A module split into role files lives in its own folder named after it.

```txt
Module/
├─ Module.ts
├─ Module.types.ts
├─ Module.constants.ts
├─ Module.helpers.ts
├─ Module.schema.ts
├─ index.ts
└─ __tests__/
   └─ Module.test.ts
```

Role files are added only when their concern exists.

An import of the folder (`./Module`) must reach `Module/index.ts` in webpack too.
webpack's `resolve.extensions` lists only code extensions, so a sibling
`Module.html` or `Module.css` never wins over the folder, and
`module.strictExportPresence` fails the build when an imported export is missing
(see `docs/troubleshooting.md`).

| File | Holds |
| --- | --- |
| `Module.ts` | only the exported function or class |
| `Module.types.ts` | interfaces and type aliases |
| `Module.constants.ts` | top-level constants |
| `Module.helpers.ts` | exported pure helpers, including former non-exported ones |
| `Module.schema.ts` | schemas |
| `index.ts` | barrel, re-exports only |
| `__tests__/` | tests and the test support that the folder owns |

A role file declares only what its name promises.

### Imports

| From | Import |
| --- | --- |
| outside the folder | the folder (`.../Module`), never a file inside it |
| inside the folder | siblings directly (`./Module.types`), never `./index` |

### Barrel (`index.ts`)

`index.ts` only re-exports from its siblings (`export ... from "./Module"`)
and only what other folders use. It declares nothing. A bootstrap file is not a
barrel, so the React/Fluent bootstrap is `src/taskpane/main.tsx`, not `index.tsx`.

### Tests

Tests live in the `__tests__/` directory of the folder that owns the module.

```txt
src/domain/pipeline/PipelineOrchestrator.ts
src/domain/pipeline/__tests__/PipelineOrchestrator.test.ts
```

This is enforced through `eslint-plugin-check-file` (`folder-match-with-fex`):
`src/foo/Bar.test.ts` is invalid, `src/foo/__tests__/Bar.test.ts` is valid.

Shared test helpers and mocks (`*TestHelper.ts`, `*Mocks.ts`) stay in the
`__tests__/` of the folder that owns them.

### Types, constants and helpers

- Interfaces and type aliases, exported or local, live in `*.types.ts`.
- Top-level constants live in `*.constants.ts`.
- Helpers live in `*.helpers.ts`, are exported and pure. They must not import
  React, Zustand, Fluent UI, Office.js, HTTP clients, or other framework/host
  APIs.

### Runtime implementation files

A main module holds only its exported function or class: no interfaces, type
aliases, top-level constants, or helper functions.

Narrow, explicit exceptions:

- `src/taskpane/taskpane/taskpane.ts` is the composition root and may keep module-level
  collaborator wiring.
- `*TestHelper.ts` files are test-support modules and may keep fixture/runtime
  setup values.

Exported runtime singletons such as Zustand stores are not treated as semantic
constants.

### Stores

Store files such as `*Store.ts` keep the store runtime and actions only. State
types go to `*.types.ts` and initial state to `*.constants.ts`.

## dharness rules

`dharness` ESLint rules enforce the anatomy above.

| Rule | Enforces |
| --- | --- |
| `dharness/strict-colocation` | each concern lives in its role file |
| `dharness/folder-ownership` | role files, tests and imports follow the module folder |
| `dharness/pure-index-barrel` | `index.ts` only re-exports |
| `dharness/role-file-shape` | a role file declares only what its name promises |
| `dharness/require-jsdoc` | every top-level declaration has a JSDoc |
| `dharness/require-variable-jsdoc` | every top-level variable has a JSDoc |
| `dharness/max-file-lines` | at most 500 counted code lines per file |

JSDoc says what the declaration is for, in English, tests included. It does not
repeat the name.

## Commit gate

Hooks extend `.dharness/lefthook.yml`. The pre-commit hook runs
`dharness check`, which runs, in order:

1. ESLint (on whole staged files),
2. react-doctor,
3. `fallow audit`,
4. `fallow dupes`, with a 3% ceiling on the whole repository.

Duplication is removed by reusing code (shared types, composition, table-driven
machines, parameterized helpers), never by raising the ceiling or ignoring files.

## Repository scripts

`check:complexity` is retired: `dharness/max-file-lines` replaces it. The other
scripts stay as complements to ESLint.

| Script | Checks |
| --- | --- |
| `bun run check:filenames` | file and folder naming, `index.ts` barrels allowed |
| `bun run check:architecture-rails` | layer rails, `WordTextLocator*` matched by module name |
| `bun run check:react-rails` | component folder anatomy |

## ESLint strategy

Prefer established ESLint plugins before adding custom scripts.

Planned plugin responsibilities:

- `eslint-plugin-check-file`: filename and folder contracts.
- `eslint-plugin-boundaries`: layer and dependency boundaries.
- `eslint-plugin-sonarjs`: Sonar-aligned maintainability rules.
- `eslint-plugin-import-x`: import/export hygiene.
- `eslint-plugin-vitest`: Vitest-specific rules.
- `eslint-plugin-jsdoc`: documentation comments.
- `dharness`: anatomy, ownership, barrel, JSDoc and file-size rules (see above).

`eslint-plugin-unicorn` is intentionally not part of the initial plan because the
project is expected to align with Sonar feedback and Unicorn can add overlapping,
opinionated diagnostics.

Custom scripts remain acceptable only for repository-specific checks that cannot
be expressed cleanly through ESLint.
