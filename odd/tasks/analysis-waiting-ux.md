# Analysis waiting UX (A6 · Pluma viva)

The analysis wait shows what is happening "behind the scenes", phase by phase. The design is the approved canvas mockup `odd/tasks/analysis-waiting-ux.mockup.html` (canvas: https://claude.ai/artifact/876sfbb231C4awz8shuneD#artboard-PlumaViva).

Branches: add-in `feat/analysis-waiting-ux` from `main`; Hub `feature/analysis-progress` from `dev`, in the worktree `D:\dev\eln\stylistic\stylistic-hub-worktrees\analysis-progress`. Delivery: `ask-on-risk`. Tests: Vitest (`bun run test`) in both repos.

## Specs

**S1. Hub: background profile.** The analysis becomes terminal (`completed`/`partial`/`failed`) as soon as its suggestions are saved. The author-profile update then runs in the background, and `analysis.profile` goes `pending` → `updated`/`unchanged`/`failed` afterwards. A canceled analysis still learns nothing.
> "Por supuesto que me parece bien que el perfil de producto se actualice en segundo plano."

**S2. Hub: live progress.** The analysis snapshot exposes an optional `progress: { pass, section } | null`:
- `pass` is `instructions`, the preference-guided correction, or `correction`, the correct-text pass.
- `section` is `reading`, `writing` or `checking`, taken from the LLM stream signals the Hub already receives (`LlmProgress`).

With parallel parts, the reported value is that of the least advanced running part. It is `null` when no part is running. It may live in memory. Documented in the Hub API docs.
> "creo que sí que puedes poner como esas secciones, pero no le pongas como un contador que va en tiempo real nomás."

**S3. Add-in: snapshot mapping and events.**
- The Hub adapter maps `progress` and `profile` into `AnalysisSnapshot`. Both are optional, so older Hubs still work.
- The pipeline emits analysis progress (pass, section) while polling.
- The apply phase:
  - emits a phase start;
  - emits, before each suggestion is written, which suggestion is being marked: id, category, anchor, suggested text, justification, n of N;
  - provides a per-category tally of the suggestions already marked.

**S4. Add-in: waiting screen.** The waiting screen replaces the wand hero and follows the mockup.
- **Illustration.** The logo's quill, with the amber star at its nib, over a logo-style document.
  > "en lugar de que sea una varita mágica, que sea el mismo pluma de escribir que se utiliza en el logo. Y que la punta donde se escribe de la pluma de escribir del logo, sea donde esté la estrellita."
- **5-node journey.** Texto, Instrucciones, Corrección, Ubicación, Marcado. When the Hub skips the instructions pass, the journey goes straight to Corrección.
- **Section pills for each pass.** "Leyendo · Anotando · Repasando". The quill reads, writes or rests to match.
- **Category pills and "+1 <categoría>" badges.** These are illustrative: never live numeric counters.
  - In Corrección · Leyendo, the category pills rotate and the status line uses the editor's voice ("Repasando la ortografía con lupa…").
  - In Corrección · Anotando, "+1 <categoría>" badges appear at an uneven pace, and amber sketch marks appear on the page.
  > "los badges no tienen necesariamente que tener información real. Salga ortografía, no estás mintiéndole al usuario. Aquí es donde nosotros jugamos lo que sería verdades a medias."
- **No AI wording.** Never "modelo".
  > "No usemos palabras como modelo. Eso le hace tener un aire muy de IA. Dale un poco de personalidad."
- **Instructions pass.** It shows an excerpt of the user's saved correction instructions.
- **No duration or "keep writing" hints.**
  > "Ese mensaje que te marqué, yo te diré que lo quites. No desesperemos al usuario antes de tiempo."
- **Marking phase.**
  - The illustration shrinks.
  - A card shows the suggestion being marked: category, the anchor struck through → the suggested text (a comment shows the anchor highlighted), and the justification.
  - Below it, a real tally: "En tu documento: Estilo 2 · Puntuación 1 …".
  > "La parte de marcado también te diría que tenemos que mejorarle, aunque no creas, si suele demorarse en agregar y pues podemos hacerlo más interesante, especialmente en la parte de abajo."
- **Cancel** asks for confirmation: "Seguir esperando" / "Sí, cancelar".
- **Accessibility.** One polite live region announces phase and section changes only. With reduced motion, the ink is static and there is no burst.
- **Minimum text size.** 12 px.

**S5. Add-in: end state.** On completion the pane goes straight to the existing results list, with no celebration screen.
> "lo que el usuario quiere ver no es una pantalla bonita al final. Lo que quiere ver son las sugerencias."

A green summary strip ("N cambios marcados en tu documento" + profile note) dismisses itself after about 5 s.
> "ese pequeño alert que tú pones arriba en verde dure unos segundos y luego se quita automáticamente"

Zero, error and cancel keep their outcome states.

**S6. Code quality.**
> "No te olvides de los patrones de diseño, de reutilizar código."

- Reuse the existing seams: `PipelineEventEmitter` observer, `AnalysisHeroShell`, the `LlmProgress` plumbing, and the results store toast-timer pattern.
- Follow hexagonal boundaries: React only under `src/taskpane/**`.
- Follow the file anatomy and the coverage tiers.

## Tasks

| ID | Specs | Repo | Route | Status | Commit |
|----|-------|------|-------|--------|--------|
| T1 | S1, S2 | hub | delegated (writer reason: parallel unit, other repo) | pending | |
| T2 | S3 | add-in | delegated (writer reason: parallel unit, disjoint surface) | pending | |
| T3 | S4, S5 | add-in | delegated (context backstop; depends on T2) | pending | |
| T4 | S1–S6 | both | inline: seam check, docs review, Word check by the user | pending | |

## Log

**L1 (2026-12-12), original request:**
> "cuando está haciendo un análisis de un texto, eh, sí, tenemos la interfaz de cargando, de espérese, de los fragmentos analizados, pero es todo. O sea, literalmente como solo tengo un fragmento para analizar, tengo que esperar muchísimo tiempo para yo tener algún otro feedback. Entonces, a mí se me ocurrió, ¿se puede tener un feedback un poquito más en tiempo real? Un poquito como por fases, más acotadas […] Quiero entretenerle con algo para que sienta que está progresando. Y por lo general, mostrar un poquito cómo van las cositas por detrás ayuda bastante."

**L2.** The design was iterated on the canvas: A → A1–A5 → A6. Impeccable critique: 26/40. All its issues were fixed. Approval:
> "Excelente. Yo creo que con esto ya lo aprobamos. No te olvides de los patrones de diseño, de reutilizar código. Y ya, adelante."

**L3. Facts found during exploration.**
- Hub: `finish` runs after `update-profile` (`analysis-workflow.ts:149-152`). The guards `status = 'running'` in `updateProfileWorkflow:87` and `setProfile` (`analysis-repository.ts:126`) must allow writes after a terminal status, but never after canceled.
- Hub: `LlmProgress` is already streamed (`pi-llm.helpers.ts:90-100`). The analysis does not forward it (`analysis-workflow.ts:38`).
- Add-in: `HubAnalysis` is a plain cast with no `profile`/`progress` fields (`HubAnalysisAdapter.types.ts:46-51`).
- Add-in: apply progress fires only after each paragraph's `Word.run` (`BatchApplyOrchestrator.ts:79-96`), and there is no applying phase start.
- Typical runs return about 20 suggestions.
