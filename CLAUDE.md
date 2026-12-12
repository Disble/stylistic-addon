# stylistic-addon — Claude Instructions

## Skills (Auto-load based on context)

When working in this project, IMMEDIATELY read the corresponding skill file before writing any code or tests.

| Context | Read this file |
| ------- | -------------- |
| Any code in this project (adapters, domain, infrastructure) | `.claude/skills/stylistic-addon-architecture/SKILL.md`   |
| Any test file (`.test.ts`), Office.js mocks, Word API assertions | `.claude/skills/stylistic-addon-testing/SKILL.md` |
| Debugging a regression, bug investigation, Word behavior mismatch | `.claude/skills/stylistic-addon-debugging/SKILL.md` |
| Publishing a version, release, tag `vX.Y.Z`, signed hub module | `.claude/skills/stylistic-addon-release/SKILL.md` |

Update the local testing skill when a regression teaches a new repo-specific lesson.

- `docs/` is the canonical home for detailed repo-specific bug forensics and operational lessons.
- When a lesson would duplicate project docs, update the relevant `docs/` page first and keep the skill as a concise pointer/checklist.

## Taskpane UI Stack

- React is allowed only under `src/taskpane/**`; do not import React, Fluent UI, or Zustand from domain, adapter, or infrastructure code.
- Use Fluent UI v9 (`@fluentui/react-components`, `@fluentui/react-icons`) for taskpane UI components and provider-level theming.
- Use Zustand for React-owned taskpane UI state instead of reintroducing manual `Set<listener>` external stores.
- Keep `src/taskpane/taskpane/taskpane.ts` as the Office/host composition root and `src/taskpane/main.tsx` as the React/Fluent provider bootstrap.
- File anatomy, dharness rules and the commit gate: `docs/linting-and-file-anatomy.md`.
- For taskpane architecture details, read `docs/architecture.md` and `.claude/skills/stylistic-addon-architecture/SKILL.md` before changing the UI stack.

## Philosophy

- This project ALWAYS prioritizes breaking changes over legacy code.
- This project consider legacy code as TECHNICAL DEBT to be paid off, not a constraint to work around.
- Each new feauture, bug fix, or refactor should be designed from the start with SOLID design patterns, clean architecture principles, and best testing practices in mind.

<!-- dharness:coverage-tiers begin — rewritten by `dharness sync`; edits here are lost. -->
Coverage targets: CORE 100%, IMPORTANT 80%, INFRASTRUCTURE 0%; classification lives
in `coverage-tiers.json`, and the wired gate enforces it. Before changing one, read
`.claude/skills/coverage-tiers/SKILL.md`, shipped by the same binary that wired this gate. dharness owns
the guide that explains the tiers; this region names no path a project lacks.
<!-- dharness:coverage-tiers end -->
