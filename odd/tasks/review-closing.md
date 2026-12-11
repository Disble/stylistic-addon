# Review closing

Objective: let the author discard not-applied cards, see when a review is finished, and close it by choice, without losing space for the cards.
Branch: `feat/review-closing` (from `refactor/suggestion-addressing` at `67680b9`, beta.6). Delivery: `ask-on-risk`, work-unit commits, nothing pushed without the user's word. Runner: Vitest (`bun run test`), checks `bun run validate`.
Approved mockup: https://claude.ai/artifact/1t9ZqNoM6sJmgyVrN5niGC (screens 1-5 and 3b). UI copy is Spanish and is quoted verbatim below.

## Specs

- **S1. Discard not-applied cards.** Each not-applied card has a "Descartar" button; the "No aplicadas" section title has "Descartar todas". No confirmation. A toast shows for a few seconds: "N sugerencias descartadas" (singular "1 sugerencia descartada") with "Deshacer", which brings the cards back. A discarded card never comes back when the document is reopened. User: "Me parece bien." (about Descartar); on the toast: "ok, dejalo". Assumption: discard removes the ledger entry and undo re-inserts the same entry unchanged, so the stored format does not change.
- **S2. Section titles.** The list shows up to three titles, each only when it has cards, with its count: "Por revisar", "Revisadas", "No aplicadas". All failed cards (every failure reason, not only not-found) go under "No aplicadas"; accepted, rejected and closed cards (including "Resuelta fuera de Stylistic") under "Revisadas". User: "Go with 1". Titles take one line and scroll with the list.
- **S3. Finished review.** When no card is left under "Por revisar" and the panel has cards, the existing bottom bar (beside the settings gear) shows "Revisión terminada" and a primary (blue) button "Cerrar revisión". It never closes by itself. User: "lo que me hace falta más bien es como una especie de botón para, entre comillas, cerrar la iteración. Y que ya no se quede ahí guardado innecesariamente cosas que tal vez ya no quiera. Pero es que pienso que tal vez eso no debería ser automático, ¿no? Sino que debería escogerlo yo misma." and "este botón más llamativo, es importante". Not-applied cards that were not discarded do not block the finished state.
- **S4. Close confirmation.** "Cerrar revisión" opens a modal dialog over the pane (Fluent Dialog). Title "¿Cerrar la revisión?"; text "Se borra el historial de tarjetas de este documento y el panel vuelve a empezar." and "Tu texto, los cambios marcados y los comentarios de Word no se tocan."; buttons "Cancelar" and "Cerrar revisión". User: "Go with 2". Confirming clears the stored review memory (the same clear operation Settings uses) and the cards on screen, and shows the initial screen with the status "Revisión cerrada.". Cancel changes nothing.
- **S5. One waiting screen.** "Analizar y sugerir" always shows the same full waiting screen as a first analysis, whether or not cards were on screen; the compact progress strip is no longer used for analysis. User: "yo pienso que debería tener la misma pantalla que la original, no sé por qué mantenemos dos pantallas diferentes para la misma acción solo porque el origen de la acción es diferente".
- **S6. New review notice.** After an analysis that replaced an earlier review's processed or failed cards, a toast says "Empezó una revisión nueva. La anterior se cerró y su historial ya no se guarda." It does not show on a first analysis. Pending cards of the earlier review keep carrying over, as today.
- **S7. Settings memory clear.** Settings "Borrar la memoria de revisión" keeps its confirmation and also clears the cards on screen. User: "en mi cabeza yo tenía que el botón de settings te ayudaba a limpiar restos que tal vez no se limpiaron de forma normal, metadatos normales, mientras que el otro botón pues solo es para la iteración actual."
- **S8. Cancelled or failed analysis.** When an analysis is cancelled or fails, the cards that were on screen come back; today they stay hidden until the pane is reopened.
- **S9. Space.** Nothing new takes fixed vertical space from the cards: the finished state lives in the existing bottom bar and the notices are temporary floating toasts. User: "La única cosa adicional que me preocupa es es el espacio que realmente queda para las tarjetas que estás proponiendo, por experiencia, te diría que no quedará casi nada de espacio".

## Tasks

| ID | Specs | Route | Status | Commit |
|---|---|---|---|---|
| T1 | S1, S2, S9 | delegated (context backstop) | done: RED 8 domain + 12 store + 3 component files + 2 wiring tests, GREEN 804/804, validate exit 0 | this commit |
| T2 | S3, S4, S7, S9 | delegated (context backstop) | pending | |
| T3 | S5, S6, S8 | delegated (context backstop) | pending | |

Route evidence: the parent session is past the long-session context backstop, so each task goes to one bounded writer, one after another (they share `ResultsPanelStore` and `App`, so they cannot run in parallel). The parent owns git and commits each task.

## Log

- **L1** (2026-12-11, user, original request): "Hay una duda que tengo del flujo, porque Ahorita estaba intentando probar la nueva beta, pero claro, se me cargó lo que ya tenía antes. Y la pregunta que yo tengo es que sucede si es que ya no tengo más sugerencias que aceptar o rechazar. Por ejemplo, en este caso se quedaron las no aplicadas. Aunque realmente las no aplicadas, pues no puedo hacer nada con ellas, porque no puedo intentar reaplicarlas ni nada por el estilo. Así que simplemente es como que la UI, entre comillas, está bloqueada hasta nuevo aviso. O hasta que mande a analizar de nuevo. ¿Qué piensas al respecto?"
- **L2** (user): "Me gustaría verlo en un mockup con un workflow." Decisions taken through mockup comments are quoted in S1-S9.
- **L3** (user, approval): "solo el 3b que no he visto la transición a loading normal, pero supongo que ya lo tienes en mente, del resto queda aprobado"
- **L4** (study, code facts): `ReviewLedger.recordAnalysis` keeps only open entries (`isOpenReview`), so a new analysis already drops processed and failed entries; `handleClearReviewMemory` (`src/taskpane/taskpane.ts`) deliberately leaves the cards on screen; `isHeroProgress` (`App.hooks.ts`) requires no cards, otherwise the compact `ProgressPanel` shows; `handleAnalyze` calls `hideResultsPanel()` and a cancelled or failed run never shows the cards again; failed cards with reasons other than not-found stay in the active group today.
- **L5** (T1): discard removes `apply-failed` ledger entries, undo re-inserts them at their positions (no stored format change); all failed cards move to one `failed` group; toast `ReviewToast` is a fixed overlay 64 px above the bottom (offset to check in Word); discard/reinstate wired through `ResultsPanelDeps` after a first version opened a second wiring channel. With a blocked ledger, discard works on screen only.
