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
- The Hub adapter maps `progress` and `profile` into `AnalysisSnapshot`. Both are required parts of the hub contract (S1, S2); there is no mode for a hub without them (see L8).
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

**S7. Add-in: fit to the approved mockup (reopened 2026-12-12).**
> "No está la animación de la pluma de escribir, no están los badges arriba. Me has dejado el contador allí, la parte de abajo de la corrección de texto no tenía nada. Todo un desastre, todo está hecho a medias. Necesito que me hagas un fit con lo que yo aprobé de los mockups."

The waiting screen matches the mockup's composition, not only its content:
- **Header row at the top.** On the left: the title "Analizando tu texto" (16/22, weight 600, fg1) and, under it, the document's name (12/16, fg3, one line with ellipsis; hidden when Word gives no title). There is no elapsed time anywhere on the screen (see L9). The centered `Title3` below the journey goes away.
- **Stacked from the top and left-aligned.** The order is header, stage, journey, the now-text (headline 15/22 weight 600 fg1, detail 12/16 fg3), section pills, category pills, marking card and tally, instructions excerpt, then a spacer and the buttons pinned at the bottom. Pane padding is 20/20/14 and the gap between blocks is 12. The stage keeps its 320×236 box and shrinks to 0.7 while marking.
- **No hub progress.** Never show the pipeline's "Fragmentos terminados" text. The headline is "Corrigiendo tu estilo" with no detail.
- **Marking hints.** While marking, the line under "Cancelar" reads "Si cancelas ahora, se conservan los cambios ya marcados.", and the confirmation hint reads "Se conservan los cambios ya marcados.". Before marking, the confirmation hint stays "Se pierde lo que ya llevamos corregido.".
- **Profile chip.** While the profile is still being learned and the screen is running, a chip "Aprendiendo tu estilo" with a slowly orbiting dashed ring sits at the top-left of the stage.
- **Mockup tokens.**
  - Marking card: radius 8, shadow `0 2px 8px rgba(15,108,189,0.08)`, category chip radius 10.
  - Instructions excerpt: quote 13/18, background `#F5F8FC`, radius 6.
  - Pills: category pill horizontal padding 10, and idle text `#707070`.
  - Journey: pending border `#8A8A8A`, pending icon `#707070`.
  - The corner star twinkles only while the quill is not writing.
- **Verification by look.** Screenshots of the real component next to the mockup, at these states: no progress, Instrucciones · Anotando, Corrección · Leyendo, Corrección · Anotando, Corrección · Repasando, Ubicación, Marcado.

The live sections, pills, badges and quill motion need the hub's `progress` (S2). The add-in session does not ship hub work: it is handed to the hub session (see L7).

## Tasks

| ID | Specs | Repo | Route | Status | Commit |
|----|-------|------|-------|--------|--------|
| T1 | S1, S2 | hub | delegated (writer reason: parallel unit, other repo) | done | hub `feature/analysis-progress`: 1423633, 76fa02d, 19ea377; test fixes c0ae4cd, 67c7024 |
| T2 | S3 | add-in | delegated (writer reason: parallel unit, disjoint surface) | done | 6f4babb |
| T3 | S4, S5 | add-in | delegated (context backstop; depends on T2) | done | 14beca4 |
| T4 | S1–S6 | both | inline: seam check, docs review, Word check by the user | pending | |
| T5 | S2 | hub | handed to the hub session `stylisctic-hub-team` (brief `.ignore/hub-brief-analysis-progress.md`) | pending | |
| T6 | S7 | add-in | delegated (context backstop: long parent session); title wiring and pill dots inline | done; Word check pending on the hub release | 38996c9 |
| T7 | — | add-in | inline: version icon URLs so Office refreshes the ribbon icon (user accepted) | done | e53564e |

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

**L4. T1/T2 verification (2026-12-12).**
- Add-in T2: lint and typecheck clean; 1218/1218 tests; coverage gate passed. The dharness fallow audit rejected an unused type re-export (`SuggestionMarkingEvent`), so it was dropped until T3 consumed it.
- Hub T1: lint flagged role-file shape, so the constants moved to `analysis-progress.constants.ts` and `rank` moved to the helpers. Backend 346/346. `analysis/` is at 100%; `analysis-repository.ts` is at 95.5% and stays above its `important` tier.
- Hub `dev` (297c8cb) had 6 failing renderer tests before any change. The user chose to fix them first. Causes: CodeMirror parses a new state for only 20 ms, so the trees were partial; one timing test froze the clock after the request had started. Fixed in c0ae4cd. A crash-loop rollback wait got a 10 s timeout. The remaining failures are timeouts that change from run to run, and they only appeared when the add-in suites ran at the same time.

**L5. T3 report (deviations accepted).**
- Ubicación runs from `onPhaseStart("applying")` to the first marking event, because T2 emits no "analysis complete" event.
- A skipped instructions pass leaves the node drawn as done, with a screen-reader prefix "Omitido: ".
- `progress: null` shows "Corrigiendo tu estilo" with no pills.
- The instructions excerpt loads through the existing `loadPreferences` prop.
- The strip note has three variants: pending, up to date, and neither.
- The elapsed m:ss is kept, as in the approved mockup.
- The profile status is read once at completion, so the strip usually says "se actualiza en segundo plano".
- Verification: lint and typecheck clean; 1329 tests passed; coverage gate passed.

**L6. Gate fixes and review (2026-12-12).**
- T3's first commit attempt was rejected by fallow: 22 unused exports, and `App` had cognitive complexity 17. The T3 writer removed the dead exports and moved surface selection into `resolveAppSurfaces`/`useApp`.
- The add-in `testTimeout` was raised to 60 s, because the taskpane integration tests import the whole pane cold during the hook's parallel run.
- Production build: 3 size warnings, none of them about resolution. `smoke:bundle` passed.
- Review assessment, add-in range c672b61..14beca4: medium, `under_budget`, no review.
- The Hub range was escalated to item 4 (async ordering), so an independent verifier ran.
  - S1: PASS.
  - S2: PARTIAL, because a part that kept streaming after a cancel re-created progress that was never cleared.
  - Fixed in 76fa02d with RED tests. `setProgress` now ignores a non-running analysis, and the workflow records progress only when the section changes, so it no longer writes on every thinking delta.
- Native review of the Hub range was granted by the user (lenses resilience and reliability).
- Native review: approved and acknowledged (lineage review-98f8b8709d536825, authority burned). Non-blocking findings:
  - R3-profile-cancel-unproved: covered by 19ea377, which was mutation-checked; dropping the cancel guard fails the test.
  - R3-profile-after-hub-fail: an analysis the hub stopped with `fail()` can still learn the profile if its workflow resumes. Intended, per the user (2026-12-12):
    > "Claro, si se ha reunido el proceso, es normal que siga normalmente."
    Pinned by a repository test.
  - R4-001: `settleProfile` in the test harness waits 15 s on a canceled analysis. Follow-up.
- T4 next: a Word check by the user. It needs `build:module` of the add-in, plus `build:server` of the Hub worktree with `--server`.

**L7 (2026-12-12). First look in Word, and the hub handoff.**
- After v1.4.0 was listed in the catalog (hub PR #49), the user saw the screen in Word:
  > "Mira, ahorita que estoy viendo por primera vez lo que sería esta pantalla funcionando, tengo que decirte que me decepcionó bastante. No está la animación de la pluma de escribir, no están los badges arriba. Me has dejado el contador allí, la parte de abajo de la corrección de texto no tenía nada. Todo un desastre, todo está hecho a medias. Necesito que me hagas un fit con lo que yo aprobé de los mockups."
- Cause 1: the hub half (T1, `feature/analysis-progress`) was never pushed, so the user's hub sends no `progress`, and every live layer stays off.
- Cause 2: the add-in reused `AnalysisHeroShell` (centered, title under the journey), and so it departs from the mockup's layout.
- The user then said:
  > "No, lo que deberías hacer es hablar con el hub. Lo que pasa es que tú no eres el hub, tú eres addon."
- So T5 hands the hub work to the hub session `stylisctic-hub-team` (message sent 2026-12-12, brief `.ignore/hub-brief-analysis-progress.md`), and S7 is added for the layout fit.
- The ribbon icon kept the old logo because Office caches icons by URL. Fixed in e53564e (icon URLs carry `?v=<manifest version>`), accepted by the user: "Así que yo te aceptaré ese fix."
- Preview harness for verification by look, kept outside git: `.ignore/preview-waiting/` (bundle with `bun build .ignore/preview-waiting/entry.tsx --outdir .ignore/preview-waiting/out --target browser --define process.env.NODE_ENV='"development"'`, screenshot with `node .ignore/preview-waiting/shot.mjs .ignore/preview-waiting/index.html <out.png>`).

**L8 (2026-12-12). No simple mode.**
> "tú has creado una versión simple porque no tenías lo del hub, y eso me parece un mal hábito. Cuando lo del hub esté listo, no, porque si no después no lo haces nunca. Sin esperarte al hub, vas ahorita mismo a borrarme así sin código muerto, sin helpers por si acaso, y sin nada de esas cosas. Todo lo que es este modo simple que te has creado simplemente porque no tenías el hub en ese momento. Vas a asumir de la mejor forma posible que lo que se está haciendo en el hub va a funcionar y va a salir todo bien y va a empatar perfectamente con lo que tú tienes en el addon."
- T6 now also removes the no-progress fallback: the optional mapping, the `pipelineMessage` copy and its plumbing, and the "older hub" docs and tests.
- `progress === null` keeps only its contract meaning, "no part running". While analysing, it renders as the preparing state.

**L9 (2026-12-12). No elapsed counter.**
> "En las capturas que estoy viendo sigue el contador de tiempo."
- "Me has dejado el contador allí" (L7) meant the counter itself, not its position. The elapsed m:ss and the wait's start time it was computed from are removed.
