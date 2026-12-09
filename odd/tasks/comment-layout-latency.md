# Comment layout latency

Objective: Accept/Reject and the apply phase must stop making the user wait for Word's background comment layout, without ever showing a suggestion as resolved when Word did not resolve it.
Branch: `perf/comment-layout-latency` from `main` (not from `diag/resolve-sync-timing`, which is never merged). Delivery: `ask-on-risk`; push/PR/build/release are the user's decisions. Test runner: `bun run test` (Vitest), plus `bun run typecheck` and `bun run lint`.

## Specs

- S1. The problem, in the user's words: "la experiencia de usuario está bastante decrementada simplemente porque tienen que esperar el Word. Y si lo piensas de cierta forma, ni siquiera el Word espera el Word, porque el Word marca el cambio instantáneamente y aunque por detrás está haciendo cosas todavía, pues el usuario ya vio el resultado. Pero nosotros no, porque nosotros esperamos hasta incluso lo que hace el Word por detrás."
  - Acceptance: on the user's real document in Print Layout, after a click the next card is usable without waiting for Word's comment layout (today 2.6–3.8 s per click). Measured with the per-sync diagnostic and confirmed by the user.
- S2. Recover optimistic UI by mitigating the reasons it was not used: "busques las razones de por qué se hacían antes y necesitamos ver formas de mitigarlas para recuperar la UI optimista".
  - S2a. Fail closed stays: a card reaches its final resolved state, sends feedback and changes the pending counts only after fresh re-observation certifies the resolution (`3decece`; `openspec/changes/simplify-replace-resolution-main-path/design.md:15`; `openspec/changes/collapse-replace-resolution-fallbacks/design.md:88`).
  - S2b. On click the card moves at once to the processed group, below the pending cards, as today after certification (`sortCards`, `src/taskpane/ResultsPanelStore.ts:183-195`). It carries a small "confirming" indicator until it is certified; then the indicator disappears and the card stays there. If certification fails, the card goes back up to the pending group with its actions and a visible error note. The user's description: "la tarjeta se va para abajo [...] con un estado optimista, y si falla, regresa otra vez arriba".
  - S2c. One resolution per card (`1a52a65` double-click race). Resolutions run strictly in click order, one at a time.
- S3. No change of Word view or any other user-facing degradation: "¿quieres empeorar la experiencia del usuario para mejorar el performance?" Draft view was a diagnostic only.
- S4. The apply phase (today ~3 s per suggestion; 51 suggestions took minutes) pays the comment layout once per batch, not once per suggestion. Same artifacts in the document as today (wrapper and inserted-side content controls, one Stylistic comment per suggestion).
- S5. Process: "la implementación, la comprobación solo puedes aprobarse después de haber pasado todo lo demás." No implementation before the user approves this document.
- S6. Data safety (standing rules): "Don't dare you touch my original file." Experiments only on copies, in a separate Word process. Analysis on copies only with a guarded selection: "si haces clic en analizar sin seleccionar un texto, vas a mandar todo el documento [...] ponte un guardrail para eso."

Assumptions (not verified, checked by T0):
- A1. On Reject, `rejectAll()` removes the text the comment is anchored to, so Word removes the comment itself; the later `comment.delete()` fails with `GeneralException` after ~2.4 s. If true, Reject pays the comment layout on the first read after `rejectAll()`, and reordering alone cannot help Reject.
- A2. Word.run batches from the same add-in reach the host in the order they are issued, so a background queue keeps click order.
- A3. Inserting the comments of a batch after its text and content-control mutations, in one later sync, leaves the same comment-to-suggestion colocation that the resolver relies on today.

## Tasks

| ID | Specs | Route | Status | Commit / evidence |
|---|---|---|---|---|
| T0 | S2, S4, S6 | inline (lab `reject-word-testing`, copy only) | done (L17) | A1 confirmed and wider; A2 not tested; A3 holds |
| T1 | S1, S2a | delegated writer (parallel with T3) | done, unit-tested; host check in T4 | resolution order: the comment change is the last host operation of a click; certification, content-control cleanup and cleanup preview run before it; at most one layout wait per click |
| T2 | S1, S2 | inline + independent verifier (Risk item 4) | done b97467b + 82ce29c (verifier L22, Word L23); native review pending the user | background resolution queue + provisional card state; built on top of `odd/tasks/suggestion-memory.md` (other session); design L20 |
| T5 | S4 | inline + independent verifier (Risk item 4) | done a4b736a + hardening (L25); native review approved (L26) | apply returns `pendingComments`; the task pane shows the results, writes the memory, then queues `insertPendingComments` first in the resolution queue (L21, L24) |
| T6 | S1, S2b, S2c | inline + independent verifier at feature end (Risk item 4) | done 045c65a (verifier L28) | queue follow-ups from the T2/T5 reviews (L27): slow-Word notice instead of a timeout (T2 R4-001, T5 R4-002); a job whose panel was replaced skips its Word call (T2 R3-001); a returned card goes before the first click-time follower still in its group (T2 R3-002) |
| T7 | S4 | inline + same verifier | done 12eb7c9 (verifier L28) | deferred-comment follow-ups (L27): comments still queued when publishing is never reached (T5 R4-001/R3-002); adapter test for `insertPendingComments` (T5 R3-003); test that a Cancel during the queue wait stops the analysis (T2 R3-003) |
| T3 | S4 | delegated writer (parallel with T1) + parent fix | done, unit-tested; host check in T4 | apply phase: comments inserted per batch in one sync |
| T4 | S1, S4 | inline on a copy (dev hub + local build); user beta still pending | partial (L19) | Accept fixed, Reject unchanged, apply ~2.3x faster per suggestion |

Route evidence: T1 (resolve path) and T3 (apply path) are independent units with disjoint edit surfaces, each several files; delegated as parallel writers (Writer trigger a, plus context backstop). T0's A3 is checked in the T4 beta. T2 changes async ordering (Risk item 4), so it gets an independent verifier.

## Log

- L1 (2026-12-09, user): "Ok, verás, yo estoy de acuerdo con eso, de que deberíamos hacer UI optimista, pero ¿sabes cuál es el problema? Que hubo varios problemas con las UI optimistas y por alguna razón que ya no recuerdo porque fue hace mucho tiempo, decidimos que iba a ser síncrona. Es decir, que siempre iba a esperar a que el resultado sea de verdad el que tiene que ser. La verdad es que deberías buscar por qué es que se hace así actualmente, porque originalmente sí que era UI optimista. Ahora, no te digo que no lo hagamos, lo que te digo es que busques las razones de por qué se hacían antes y necesitamos ver formas de mitigarlas para recuperar la UI optimista, porque en algo tienes razón. Pues de que la experiencia de usuario está bastante decrementada simplemente porque tienen que esperar el Word. Y si lo piensas de cierta forma, ni siquiera el Word espera el Word, porque el Word marca el cambio instantáneamente y aunque por detrás está haciendo cosas todavía, pues el usuario ya vio el resultado. Pero nosotros no, porque nosotros esperamos hasta incluso lo que hace el Word por detrás."
- L2 (2026-12-09, user): "Okay, pruebo hasta el paso 2. Porque no hay OpenSpecs ahorita. Ya no usamos SDDs ni OpenSpecs. Utilizamos ODDs. Y pues la implementación, la comprobación solo puedes aprobarse después de haber pasado todo lo demás. Al paso 3 tiene que ser en ODD."
- L3 (2026-12-09): history. The only "optimistic UI" (`595f8d1`, 2026-03-11) only disabled the buttons; it already awaited Word. The UI has always waited for the full resolution. What was decided, with evidence, is never to report success without verification: `3decece` (queued `accept()`/`reject()` reported success while Word silently did nothing), `1a52a65` (false "already resolved", wrong positive feedback, double-click race), and the fail-closed rules quoted in S2a. Current wait: `src/taskpane/ResultsPanelStore.ts:203-297`, `src/domain/review/ReviewSessionMediator.ts:82-100`. There is no automatic navigation to the next card; the user clicks it.
- L4 (2026-12-09): evidence, measured with diagnostic beta `1.3.1-beta.1` (per-sync timing) and the lab (`reject-word-testing/BITACORA.md`, "Paso 1 y 2").
  - Real document, 28 clicks: one sync per click waits 2.2–2.6 s; every other sync takes milliseconds; the cost does not change as content controls and tracked changes drop. On Reject the slow sync is the comment delete, which then fails with `GeneralException`. On Accept it is the first read after the comment delete. Ruled out live: AutoSave, Navigation pane, other add-ins, session length.
  - Copy in a separate Word process, production panel: Print Layout 3.4–3.8 s per click, Draft 0.42–0.53 s, Print Layout again 3.4–3.5 s.
  - Lab, edits on screen in Print Layout: tracked text change ~90 ms; content control insert/delete ~90–110 ms; comment insert or delete ~2.4–2.6 s on the next read. After an idle pause the read costs: 0 s → 2.5 s, 1.5 s → ~1.1 s, 3 s → 2 ms, 6 s → ~60 ms. Five comment inserts in one sync cost 2.8 s, five deletes 2.5 s.
  - An empty `context.sync()` with nothing queued does not reach Word (0 ms); every measurement must time a real read.
  - Unexplained once: two text inserts at the start and end of the document took ~2 s in the mutation sync in one run, and 16–31 ms in the previous run.
- L5 (2026-12-09): design.
  - Word lays out comments in the background whether or not we wait. The add-in waits only because it reads from Word before that layout finishes. The user's reading time (seconds per card) is longer than the layout, so a click that does not read after the comment change is not blocked.
  - T1 alone fixes Accept: the comment delete becomes the last operation, with no read after it in the click. It also removes the double wait seen once (5.2 s).
  - Reject needs T2 if A1 holds: the comment disappears with `rejectAll()`, so the certification read itself pays the layout. T2 runs certification in a serial background queue; the card goes provisional at once and final only when certified (S2a–S2c). Feedback and pending counts move only on certified results.
  - Mitigation map:
    - false success → certification still runs, and the provisional state is never shown as resolved;
    - double click → the existing state machine plus queue dedupe by card id;
    - closed pane or Word with work still queued → residue is left; the existing comment cleanup preview and the orphan content-control backlog item cover it;
    - user edits between the click and certification → the same locate and certify path as today, which fails closed.
  - T3 groups the comment inserts of the apply phase into one sync per batch: about 51 × 2.5 s becomes one or a few 2.8 s waits.
  - Alternative, not chosen (product decision): stop creating Word comments and keep the justification only in the panel. That removes the cost entirely but loses the justification in the document, and the resolver's colocation identity depends on the comment.
- L6 (2026-12-09): Engram mirror `odd/comment-layout-latency/tasks` pending. The Engram project is ambiguous (`stylistic` / `stylistic-addon`) and nobody has chosen one yet.
- L7 (2026-12-09, user, correcting me): "No, eso es mentira. Y te lo digo porque estoy usando la aplicación. Cuando confirmas una tarjeta se va, porque las tarjetas siempre se quedan arriba, las nuevas, y están básicamente en orden". Verified: `sortCards` (`src/taskpane/ResultsPanelStore.ts:183-195`) orders active → processed → not-found on every update (`:315`). My earlier claim came from reading only the filter selector. S2b rewritten.
- L8 (2026-12-09, user, after the map of today's behavior and my order proposal): "Ok, te lo pruebo de esta forma entonces." Decision: T1 and T3 now; suggestion memory first, then T2 (optimistic UI) on top of it.
- L9 (2026-12-09, user): the memory is owned by a separate session ("va a ser una sesión independiente de ti que va a trabajar por su cuenta"), `stylistic-addon-fa`, in worktree `../stylistic-addon-worktrees/suggestion-memory` (branch `feat/suggestion-memory`). Handoff sent with the user's verbatim request and process rules.
- L10 (2026-12-09): T1 design. Inside the resolve `Word.run`, the order becomes execute → metadata cleanup → inspect-after → cleanup preview (computed in the same run, excluding the comment about to be deleted) → comment delete as the last host operation, with no read after it. The mediator uses that preview instead of a separate `getCleanupPreview` run after resolving. Comment-only path: content-control delete → inspect → preview → comment delete last. On Reject, if A1 holds, the reads after `rejectAll` still wait; T1 makes that no worse.
- L11 (2026-12-09): T3 design. The apply command creates the content controls and the text change but not the comment. It returns the comment content and the content-control tag. After the loop, the orchestrator inserts every pending comment in one `Word.run` on the content control's range, with one sync. If that batch fails, it retries per item; a comment that still fails is logged and never fails the apply (the resolver already tolerates a missing comment). Comment-only suggestions are deferred the same way.
- L12 (2026-12-09): T1 done. On both resolve paths the comment delete is the last host operation, with no read after it. The cleanup preview is computed in the same run and excludes the comment being deleted (`computeCleanupPreview`). The mediator uses the returned preview and falls back to `getCleanupPreview()` only for error results. RED was 13 tests; GREEN.
- L13 (2026-12-09): T3 done. The apply command no longer inserts comments; it returns `pendingComment` (tag + content). `PendingCommentExecutor` runs one `Word.run`: it reads the content-control tags once, then inserts every comment and syncs once. The parent replaced the writer's per-item retry: Office.js batches are not transactional, so a retry could duplicate comments that Word already inserted. Now a failed insert is logged and not retried; a missing content control is skipped and logged. The apply never fails because of a comment. The retry change had RED (4 tests), then GREEN.
- L14 (2026-12-09): checks. Full suite: 80 files, 641 tests passing. `typecheck`, `lint` (0 warnings), architecture rails, filenames and complexity all pass. Two taskpane tests timed out once under load and pass on their own (known flakiness). Not verified in Word: A1 (Reject), A3 (a comment on the content-control range stays colocated), and that the comment `id` is still loadable after `acceptAll`/`rejectAll`. All of these go to T4.
- L15 (2026-12-09): commits `523bf2e` (T1) and `e7c5200` (T3). RDD assess over 173ce20..HEAD (untracked excluded): risk medium, review_due false (`under_budget`), boundary pending.
- L16 (2026-12-09, user): "Sobre el engram y el proyecto tiene que ser en esta misma carpeta, stylistic addon." Engram mirror `odd/comment-layout-latency/tasks` saved under project `stylistic-addon`.
- L17 (2026-12-09): T0 done in the lab, on a copy of the manuscript in its own Word process, Print Layout, at ~61 % of the document. It used autorun `t0` in `reject-word-testing/src/taskpane/taskpane6.ts`; the log is `reject-word-testing/t0-comment-layout-2026-12-09.log`. The original's hash was `00c01ac07fe219bc` before and after; its Word process was never touched. Production was not loaded: that would mean quitting the installed hub, which serves the user's open original. The probe mirrors the new T3/T1 order.
  - T3 apply: four suggestions (wrapper CC, tracked mutation, suggestion CC) took 2,036 ms. Their four comments went in one batch, with a sync of 85 ms and a next read of 84 ms.
  - A3 holds: every comment is colocated with its wrapper (`Inside` for replace, `Contains` for delete-only); both relations are in `OVERLAPPING_RELATIONS`. The comment `id` is unchanged after `acceptAll` and `rejectAll` whenever the comment survives.
  - T1 per click, by case:

    | Case | Click | What happened |
    |---|---|---|
    | Replace + accept | 383 ms | The layout wait (1,953 ms) lands on the read after the click. |
    | Delete-only + reject | 426 ms | The wait (2,144 ms) lands after the click. |
    | Replace + reject | 2,365 ms | A1 confirmed: `rejectAll` removes the inserted text and Word deletes the comment itself. The first read after execute (metadata cleanup) pays 2,289 ms. |
    | Delete-only + accept | 2,423 ms | A1 also applies to accept: accepting the deletion removes the commented text, so Word deletes the comment. The inspect read pays 2,075 ms. |

  - Conclusion: T1 removes the wait whenever the comment survives the resolution. When Word deletes the comment itself (reject of replace, accept of delete-only), any read after execute pays it, and certification has to read. Those two cases need T2 (certify in the background) or a comment anchor that survives both outcomes. Anchoring on the whole wrapper range would survive for replace but not for delete-only + accept, and it changes the artifacts (S4). That is a product decision.
- L18 (2026-12-09, user): "Si puedes cerrar el hub, el Word mío no depende de que siempre esté abierto, depende de estar abierto cuando lo vaya a usar. Ahorita no estoy en casa, si que no lo voy a usar". Later: "Sobre los caminos, ya dijimos que iríamos sobre UI optimista. Además, no estaré disponible, así que avanza lo que puedas con lo aprobado."
- L19 (2026-12-09): T4 on a copy with the real panel. The installed hub was quit and a dev hub was run with `--module` pointing at a local build; the copy's `webextension2.xml` was pointed at the hub add-in, version 1.3.1.1. A/B on fresh copies with the same instrument: UIA invoke, then poll the cached button until the card leaves. Guarded selections of about 4,000 characters, Print Layout. The original's hash was unchanged; the installed hub was restarted afterwards.

  | Measure | main (173ce20) | this branch |
  |---|---|---|
  | Accept, replace | 1.9–2.5 s (n=3) | 0.60–0.74 s (n=3) |
  | Reject, replace or style | 1.75–1.87 s, one at 6.7 s (n=3) | 1.98–2.02 s (n=3) |
  | Acknowledge, comment-only | — | 0.36 s |
  | Apply, per suggestion | 1.45 s (16 in 23.2 s) | 0.62 s (26 in 16 s) |
  | Apply, tail after the last suggestion | ~1 s | ~10 s (comment batch) |

  - The comment-layout cost of the batch grows with the number of comments; it is not a fixed ~2.8 s. Even so, the whole apply phase dropped from 1.45 to about 1.0 s per suggestion. Every comment overlapped a Stylistic content control (55/55).
  - Follow-up for T2: put the final review-state read before the comment batch, so the comment batch is the last host operation of the apply phase. Then the cards appear about 10 s sooner. The layout cost would land on the first click's certification, which T2 runs in the background.
- L20 (2026-12-09): T2 design. Branch `feat/optimistic-resolution` = this branch + `feat/suggestion-memory` (7399db5). The user approved optimistic UI ("ya dijimos que iríamos sobre UI optimista", L18).
  - Click: the existing guard (`isFailed`, `isResolving`, `hideActions`) decides whether the click counts; a second click on a queued card is ignored (S2c). The card moves at once to the processed group, hides its actions and sets `isResolving`. The card shows "Confirmando en Word…" with a small spinner (S2b). `state`, summary counts, CTAs and feedback do not change yet (S2a).
  - Queue: a serial `ResolutionQueue` in the task pane runs the mediator calls one at a time, in click order (S2c). The feedback comment is captured at click time.
  - Certified (`accepted`, `rejected`, or a terminal manual-review status): the same update as today. The card stays in the processed group with its final state and note.
  - Not certified (`unobservable`, `error`, or an exception): the card goes back to its previous group (active), with its actions and a visible note (S2b). Notes: "(Word no confirmó la resolución; reintentá)" and "(no se pudo resolver; reintentá)". The status bar error is kept.
  - Other actions that touch Word (analyze, comment cleanup, disable Track Changes, clear review memory) first wait for the queue to drain (`whenResultsPanelResolutionsIdle`). This keeps Word host order the same as click order (A2 is not needed).
  - Closing the pane with jobs still queued: jobs that never started did not touch Word or the ledger, so on reopen those cards are pending again (fail closed). A job interrupted while running is reconciled by the review ledger (suggestion-memory).
- L21 (2026-12-09): T5 as proposed in L19 would not help. The cards render only after `recordAnalysisInLedger` writes the review memory to Word (`TaskpaneAnalysisHandlers.ts` `publishAnalysisResults`), and that write's sync would wait for the comment layout instead. What would help is to return the pending comments from apply and insert them after publishing, as the first job of the resolution queue, so that clicks queue behind it. That changes `IDocumentPort` (the apply result plus a new insert method), so it is left as a proposal for the user.
- L22 (2026-12-09): T2 committed as b97467b. An independent verifier (Risk item 4) found one blocker. A confirming card counted in the "failed" filter chip before certification, which violated S2a. It also flagged four hardening points:
  - a late result could land on a replaced panel;
  - a double click on Retry could run twice during the queue wait;
  - a Cancel click during the wait was lost;
  - clearing the memory did not wait for the queue.
  The peer stylistic-addon-fa approved the change to `handleClearReviewMemory`. All five are fixed, each with a regression test. Rechecked: the verifier's probe now shows equal chip counts before and during confirmation. Full suite 751/751; typecheck, lint, rails and complexity are clean. Navigation is still not queued; that needs a host check (T4).
- L23 (2026-12-09): T2 host check on a copy. Same safety model as L19 (dev hub with `--module`, build 82ce29c, Print Layout, guarded selection of 3,315 characters, 17 active cards).
  - Two Accepts invoked 40 ms apart. Each card left in 30–40 ms, and both were certified ("Aceptadas 2").
  - Accept and Reject invoked 2 ms apart:
    - At 0.4 s both cards had left. The chips were unchanged (Alta 12, Media 3, Aceptadas 2), which matches S2a.
    - At 7.6 s the Accept was certified (Alta 11, Aceptadas 3).
    - At about 12 s the Reject was certified (Alta 10, Rechazadas 1).
    - In the copy, the selection went from 43 revisions, 15 comments and 29 CCs to 37, 13 and 25, so both resolutions were done in Word.
  - No card came back with a note. The confirmations were serial, in click order.
  - Afterwards: the copy was closed with Quit(0), the dev hub stopped, the installed hub restarted, the original's hash was unchanged (00c01ac07fe219bc), and the scratch was deleted.
  - Native review (RDD) of 298ca4b..82ce29c: assess returned risk high (item 4 escalated), review_due true. The preflight is stuck at collect `intended_untracked_selection_required`: the selection JSON schema (gentle-ai.review-intended-untracked-selection/v1) is not documented in `--help`, and four guessed shapes were rejected. START also needs the user's consent. Pending, for the user.
- L24 (2026-12-09): User, verbatim: "Pide la revisión ahorita, la apruebo y salgo de nuevo. Dice la aparición, hazlo de una vez".
  - Native review of T2 (298ca4b..82ce29c, lenses resilience and reliability; the user granted consent). Approved and acknowledged; authority burned. The preflight needed `--untracked-scope=exclude --expected-untracked-inventory=...` on the selectorless STATUS.
  - Four advisory findings were left as follow-up:
    - R4-001: a hung resolution blocks every queued Word action with no timeout or visible status.
    - R3-001: a job queued before a panel replace still calls Word; only its UI update is skipped.
    - R3-002: `returnToOrigin` appends the card at the end when its follower was also queued.
    - R3-003: no test asserts that a Cancel during the queue wait stops the analysis.
  - T5 implemented per L21. `ApplySuggestionsResult.pendingComments` and the domain type `PendingSuggestionComment` are new, as is `IDocumentPort.insertPendingComments` (WordAdapter delegates to `PendingCommentExecutor`). `BatchApplyOrchestrator` no longer inserts comments. In `publishAnalysisResults`, the analysis and retry paths queue the insertion through `queueResultsPanelWordTask` after rendering.
  - Tests: the orchestrator returns the comments without inserting them; the task pane shows the cards and writes the ledger before the insert, and a click waits for the insert. Full suite 751/751; lint, typecheck, rails and complexity are clean.
- L25 (2026-12-09): T5 checks.
  - Independent verifier: no blockers. I applied its non-blocking points:
    - the comments are queued in a `finally`, so a render failure cannot lose them;
    - a rejected insert is caught and logged, so no rejection goes unhandled;
    - new tests pin the retry path and the ledger-unusable fallback, plus the insert-failure test.
    Full suite 754/754; lint, typecheck and complexity are clean.
  - Word check on a copy (same safety model; build a4b736a, guarded selection of 3,189 characters, 21 applied):
    - the cards showed and an immediate Accept left in 41 ms and was certified;
    - the copy then held 20 Stylistic comments and 40 CCs in the selection, so every comment was inserted and the accepted one's was removed.
    - The analysis-to-cards time was 119 s, mostly backend. There was no A/B against main in this run, so the saving on the ~10 s comment tail is not measured here.
  - Cleanup: Quit(0), dev hub stopped, installed hub restarted, original hash unchanged (00c01ac07fe219bc), scratch deleted.
  - RDD assess for 82ce29c..5d4d038: risk medium, review_due false (under_budget). Its Risk line names item 4 (the queue), and escalating that needs the user's consent for START, so native review of T5 is pending the user. The independent verifier already ran (L25).
- L26 (2026-12-09): User, verbatim: "Tienes mi consentimiento de hacerla tu. Solo no toques mi archivo". Native review of T5 over 82ce29c..7c96980 (committed-only, assess escalated with item 4): lenses resilience + reliability, consent granted by the user's message, lineage review-c9da586e5b346e85 approved and acknowledged (authority burned). The reliability capture failed once in preflight when launched concurrently; the bound STATUS reoffered the same slot and the relaunch was admitted. Advisory findings, all non-blocking, recorded as later work:
  - R4-001 / R3-002 (WARNING): the comments now depend on publish running and the task pane staying alive until the queued job runs; a dropped job only logs on rejection. Parent check: apply is the last pipeline handler and `onComplete` queues the insertion synchronously, so the window is narrow (an observer throwing between `applySuggestions` and `emitComplete`, or closing the pane mid-insert, which already lost work at baseline). Possible hardening: re-derive pending comments from the ledger, or surface a status.
  - R4-002 (SUGGESTION): the insertion job has no timeout or visible status; clicks wait behind it (same root as the T2 R4-001 follow-up).
  - R3-001 (WARNING): the review state is now read before the comments exist. Already ruled out in L25: `DocumentReviewStateInspector` counts content controls only.
  - R3-003 (SUGGESTION): no adapter-level test for `WordAdapter.insertPendingComments` delegating to `PendingCommentExecutor` and never rejecting.
- L27 (2026-12-09): User, verbatim: "Dale de una vez. Una vez termines con eso, vas a comunicarte con el otro worktree para hacer un merge de trabajo y crear continuamente entre ustedes una beta release para probar todo". Scope: the advisory findings of the T2 and T5 reviews, as T6 and T7. Design decision: no timeout that releases the queue. Office.js batches are not transactional and the job may still finish in Word, so starting the next job early would break S2c (click order) and could resolve against a half-done state. Instead, a job that runs longer than 10 s shows a notice in the results panel ("Word sigue trabajando…") and logs a warning; the notice clears when the job ends. Closing the task pane mid-insert stays out of scope (it already lost work at baseline). Afterwards: merge with the peer worktree and a beta release, coordinated with stylistic-addon-fa.
- L28 (2026-12-09): T6 (045c65a) and T7 (12eb7c9) checks. RED first for the new queue module, the stale skip (Word called twice), the return position ([s-3, s-1, s-2]) and the comment fallback; the Cancel-during-wait and adapter tests pin behaviour that already held. Independent verifier (Risk item 4): no blockers; S1, S2b, S2c and S4 met; test, typecheck and lint clean (763/763). Its suggestion became a regression test: a failed slow job clears the notice and the next job still runs. Non-blocking note kept: a click skipped because its panel was replaced is silent, so the ledger may still list it as pending (by design, L27). Not checked in Word.
