# Suggestion addressing (architecture analysis)

Objective: find the architectural causes behind the "No encontrada" family and the 259-character apply failure, and replace the accumulated compensations with one simple, validated design.
Status: revision 2 of the analysis. Authorized so far: P0 (measure) and, in P1, rows 7 (L4), 1, 4 and the unused candidates of 10 (L10), and rows 2 and 3 (L13, confirmed in L14). Since L17 the cleanup continues without a question per row, wherever the measurements decide. Branch `refactor/suggestion-addressing`. Not authorized: anything that loses a working case, the product decisions D1 to D5, P3, publishing. Revision 1 (sha256 `7b6505a3…`) was judged (see `## Judgment Day`); revision 2 folds in the confirmed findings and S4, and has not been re-judged. Test runner for any later work: `bun run test` (Vitest), `bun run validate`.

## Specs

- S1. The user's request, verbatim: "Te voy a pedir que hagas una investigación a nivel de arquitectura de software, un nivel por encima de código del bug para que para no quedarnos con parches que solo solucionan el síntoma pero no la enfermedad."
- S2. The user's request, verbatim: "Quiero que subas una capa más incluso y hagas un análisis todavía más amplio de la arquitectura. Porque incluso la arquitectura misma debe ser coherente a todos los niveles. No solo se trata de hacer parches en arquitectura uno tras otro y luego tenemos un Frankenstein arquitectónico que luego nadie sabe cómo funciona. Luego quiero que hagas un judment day de lo que concluyes."
- S3. Standing constraint from `odd/tasks/same-sentence-context-drift.md` S2, verbatim: "el problema principal no es que no se pueda corregir sino que se rompe todo lo demás, efecto domingo o efecto teoria del caos [...] proteger los recursos originales y poder asegurarte que no rompes nada retroactivamente".
- S4. The user's method, verbatim: "Estos problemas de arquitectura hay que resolverlos no poniendo más tiritas encima de las que ya tenemos, sino que lo primero que tenemos que hacer es limpieza. Es decir, nosotros tenemos 15 tiritas sobre la herida. Hay que quitarlas todas, limpiar la herida, desinfectar y luego sí poner una gasa como corresponde. [...] Hay que quitar todo lo que no sirva. Obviamente hay que medir para saber qué es lo que sirve y qué es lo que no sirve. Si no, vamos a quitar cosas que sí servían y las vamos a tirar de gana. Y de pronto la app no va a funcionar. Pero no significa eso que por el miedo a romper la app no vamos a quitar cosas. Tenemos que limpiar bien, preparar una arquitectura correcta y validada y luego sí aplicarla. Sin legacies, sin código muerto, sin código por si acaso, sin funciones adicionales, ni bifurcaciones, ni 5 fallbacks de por si acaso sucede esto, entonces esto y esto y esto. No. Lo que funciona tiene que mantenerse. Simple es mejor que complejo."

## Findings

Each finding says how it was established: **verified** (read in the code or docs at the cited lines), **inferred** (follows from verified facts, not observed in Word), or **unverified** (needs a Word host check).

### The shape of the system

- F1 (verified). A suggestion is addressed in two different ways during its life.
  - After apply, by identity: content-control tags `stylistic-operational-wrapper:{id}` and `stylistic:comment-only:{id}` (`docs/architecture.md:449-456`, `:819-831`). Accept/Reject, restore and cleanup use them and fail closed. Navigation uses them first and falls back to text search when the artifact is absent (`docs/architecture.md:458-462`).
  - Before apply, by description: the strings `context` and `anchor` (`src/domain/suggestion/Suggestion.types.ts:39-49`).
- F2 (verified). The location is known when the text is read, and discarded there.
  - `WordTextSourceAdapter.getTextToAnalyze` loads the actual `Word.Paragraph` items (`src/adapters/word/WordTextSourceAdapter.ts:17-42`). For a selection it reads the whole paragraphs the selection touches (`:18-30`).
  - `buildStructuredParagraphText` flattens them into one string and adds characters Word does not hold: a leading `\t` for indented paragraphs and `\n\n` between paragraphs (`src/adapters/word/WordTextSourceAdapter.helpers.ts:25-32`).
  - `TextSource` carries only `text`, `isSelection` and `documentUuid` (`src/domain/TextSource.types.ts`).
  - Suggestions are flattened into `ctx.rawSuggestions` without their chunk (`src/domain/pipeline/handlers/AnalyzeChunksHandler.ts:139`), and the hub's parts do not match the add-in's chunks: "The add-in finds suggestions by their text, so parts need not match its chunks." (`stylistic-hub/src/backend/analysis/parts.ts:6`).
- F3 (verified). Apply rebuilds the location by fuzzy search in the live document.
  - The context is searched in the whole body (`src/adapters/word/location/SuggestionTextRangeLocator.ts:99-103`), also when the analysis came from a selection.
  - The first match always wins, at four places (`src/adapters/word/WordTextLocatorAdapter.ts:80`, `:104`, `:140`, `:157`). The only uniqueness check is on the shortened prefix (`src/core/text-search/TextSearchCore.ts:108-129`), not on the searched text.
  - The search is three attempts: exact, `ignorePunct + ignoreSpace`, then a whitespace-insensitive scan with locator shortening (`WordTextLocatorAdapter.ts:111-162`).

### Symptoms

- F4 (verified). A located range may be a proxy, and callers treat it as exact.
  - For text over 256 characters the scan returns the range of the shortest unique *prefix* (`TextSearchCore.ts:108-129`, `WordTextLocatorAdapter.ts:68-80`).
  - This is the normal path for contexts, which are paragraph-sized and often longer than 256 characters. The locator then widens to the whole paragraph or retries there (`SuggestionTextRangeLocator.ts:120-131`, `:153-164`), and takes the first anchor match in it.
  - Track-change apply wraps a proxy anchor range (`src/adapters/word/apply-suggestion/ApplySuggestionOperationalWrapperResolver.ts:49`), searches the whole anchor inside it (`:123-133`), misses, and returns an error without removing the wrapper (`src/adapters/word/ApplySuggestionCommand.ts:186-191`). This is the 259-character failure.
  - Comment-only apply wraps the located range directly (`ApplySuggestionCommand.ts:312`). With a proxy it succeeds, and the control and its comment cover only the prefix. No error is raised.
- F5 (verified by reading, not reproduced). An anchor that occurs more than once in its context, or in its paragraph when the locator widened (F4), resolves to the first occurrence (`SuggestionTextRangeLocator.ts:138-142`). The hub only checks `context.includes(anchor)` (`stylistic-hub/src/backend/analysis/parts.ts:40`). The pair (context, anchor) cannot say which occurrence the model meant.
- F6 (verified). The batch's own mutations invalidate the descriptions still waiting. Two compensations exist: ordering by context position (`src/adapters/word/BatchApplyOrchestrator.helpers.ts:28-46`) and the context rebase (`:79-148`), which fails closed outside one narrow shape (`docs/architecture.md:408-416`). The two drift failures of 2026-12-10 are outside that shape (L1).
- F7 (verified). A third compensation is dead. `Suggestion.positionHint` (snapshot version, paragraph id, offsets: `Suggestion.types.ts:14-32`) has no producer in `src/` outside tests; `odd/tasks/hub-analysis-adapter.md` L14 recorded the same on 2026-10-18 and answered it with context ordering instead of a producer. With production input the hint branch of `sortByDocumentPosition`, `rebasePendingSnapshotHints`, `reseedSuggestionHintFromLatestPatch` (`src/adapters/word/BatchApplyOrchestrator.ts:179-203`, `:324-417`) and `WordAdapter.rereadSuggestionPositionHint` (`src/adapters/word/WordAdapter.ts:108-155`) return early or are skipped. It is a half-built coordinate scheme: the consumer was written, the producer never was.
- F8 (verified by reading, not reproduced). The re-analysis guard uses text as identity: it drops every new suggestion whose `anchor` equals the original text of any pending Stylistic artifact anywhere in the document (`src/domain/pipeline/handlers/GuardAppliedHandler.ts:38`, `src/adapters/word/WordAppliedSuggestionInspector.ts:27-47`). Its stated purpose is real: stop a second tracked change on text Word still exposes inside a deletion (`GuardAppliedHandler.ts:5-14`).
- F9 (inferred). Re-analyzing text that holds pending tracked changes sends both sides to the model: the read uses `paragraph.text` with no revision handling (`WordTextSourceAdapter.helpers.ts:25`), and the docs state that Word's paragraph text then holds the inserted and the deleted side, "`fueronfue`" (`docs/architecture.md:391-392`). Not checked in Word for the read path.
- F10 (verified). Failure reasons are inferred from Spanish message substrings (`BatchApplyOrchestrator.helpers.ts:61-67`). The 259-character failure matched none and was logged as `command-error`, stage `unknown`.
- F11 (verified by counting, with existing measurements). One track-change apply is its own `Word.run` with about ten host round-trips and three to five searches (`ApplySuggestionCommand.ts:125-240`). Measured: four suggestions applied in 2,036 ms, a tracked text change costs about 90 ms and a content-control insert 90-110 ms (`odd/tasks/comment-layout-latency.md:52`, `:78`). So roughly 500 ms per suggestion, most of it not the mutation itself. The cost of the body-wide search on a large document has not been measured. Performance is a side benefit to measure, not the reason for this work.
- F12 (verified text, unverified need). The stated reason for one `Word.run` per suggestion is "to avoid stale ranges after OOXML insertions" and for end-first order "to prevent Content Control boundary interference" (`BatchApplyOrchestrator.ts:11-15`), but the mutation is now `insertText(..., replace)` (`ApplySuggestionCommand.ts:397-400`). Whether either rule is still needed is unknown.
- F13 (verified). Deduplication is a second text identity: lower-cased `context:anchor` (`src/domain/pipeline/handlers/DeduplicateHandler.ts:62-77`). Two real targets that share context and anchor text collapse into one before apply.
- F14 (verified). There are two apply entry points. The pipeline applies through `ApplySuggestionsHandler`; a retried analysis applies straight through `documentPort.applySuggestions` with no read, guard or deduplication stage (`src/taskpane/TaskpaneAnalysisHandlers.ts:151-158`). Analysis is asynchronous and can be retried after the fact.
- F15 (verified). The mutation itself is followed by more text search: the inserted side of a replace is re-found by searching `suggestedText` in the wrapper and then in the paragraph, because "Office.js only guarantees that `insertText(..., replace)` returns a `Range`" (`src/adapters/word/apply-suggestion/ApplySuggestionReplaceRangeResolver.ts:76-151`).
- F16 (verified). Branches for older artifacts remain in the apply path: reuse of a parent operational wrapper, the `chunk\d+-\d+` tag check, and the comment-only "delete the covering control and locate again" (`ApplySuggestionOperationalWrapperResolver.ts:61-120`, `ApplySuggestionCommand.ts:279-308`). Whether any still fires on current documents is unknown.
- F17 (verified, minor). The domain entity carries adapter concerns (`positionHint`, `WordArtifactRef`: `Suggestion.types.ts:71`, `:106`) although `docs/architecture.md:46-47` places content controls behind adapters; and `docs/architecture.md:375-387` still names apply the "robust path".

### Root causes

There are two, not one.

1. **Locate has no contract.** `TextLocator.locate` returns a `Word.Range` that may be the exact text, a prefix of it, or one of several matches, and nothing says which. F4, F5 and F10 follow from this alone; a perfect address would not fix them.
2. **The read boundary is a lossy projection with no way back.** The add-in knows which paragraph every character came from, discards that, and later rebuilds it by searching for text in a document that has changed since, partly by its own hand. F3, F6, F7, F8, F13 and the drift failures follow from this. It is the mirror image of the error already fixed after apply: "the system confuses a partial operational handle in Word with the full domain identity" (`docs/replace-suggestion-identity-proposal.md:38-39`).

Every mechanism below was a reasonable local answer to one symptom of these two causes.

## Inventory of compensations

What S4 calls "tiritas". Each is kept, replaced or deleted by evidence, not by opinion. "Evidence" names what must be counted in real runs before deciding; where static analysis already proves the answer, it says so.

| # | Mechanism | Where | Evidence to decide |
|---|---|---|---|
| 1 | Relaxed search (`ignorePunct`, `ignoreSpace`). **Deleted (L10)** | `WordTextLocatorAdapter.ts` | how many locates it resolves, and whether the range it returns is the exact text |
| 2 | Whitespace-insensitive scan, quote and diacritic normalization. **Deleted (L14), knowing it costs one working case (M5)** | `TextSearchCore.ts:21-103` | how many locates need it; which normalization actually differed |
| 3 | Locator shortening to a unique prefix. **Deleted (L14)** | `TextSearchCore.ts:108-129` | how many contexts and anchors exceed 256 characters |
| 4 | First-alphanumeric retry. **Deleted (L10)** | `WordTextLocatorAdapter.ts` | whether it ever resolves a locate |
| 5 | Paragraph expansion and retry-in-paragraph. **Deleted (L17, M6)** | `SuggestionTextRangeLocator.ts:120-164` | how often; how often the paragraph holds the anchor more than once |
| 6 | Context ordering | `BatchApplyOrchestrator.helpers.ts:28-46` | needed while targets are searched in mutated text; gone when they are not |
| 7 | Position hints. **Deleted (L5)** | `BatchApplyOrchestrator.ts`, `WordAdapter.ts:108-155`, `Suggestion.types.ts:14-32` | proven dead statically (F7): deletable with no behavior change |
| 8 | Context rebase and post-mutation re-read | `BatchApplyOrchestrator.helpers.ts:79-190`, `ApplySuggestionCommand.ts:353-368` | how many locates the rebased context rescues |
| 9 | In-wrapper anchor re-search. **Kept: it has one use no other code covers (M7)** | `ApplySuggestionOperationalWrapperResolver.ts:123-133` | how often the wrapper is reused instead of created (the only case that needs it) |
| 10 | Replace-range resolver, three candidates. **Reduced to the one that ran (L10)** | `ApplySuggestionReplaceRangeResolver.ts` | which candidate is selected, per run |
| 11 | Wrapper reuse, `chunkN-M` tags (**tags deleted, L17**: no current writer, none in the 2,653 tags of 27 old copies), comment-only delete-and-relocate | F16 | whether any fires on current documents |
| 12 | Guard by anchor text. **Measured (M7): it serves and it can drop valid suggestions; its rule is Q5** | `GuardAppliedHandler.ts:38` | drops per analysis, and how many were true duplicates |
| 13 | Deduplication by `context:anchor`. **Measured (M7): never fired in the corpus; its rule is Q6** | `DeduplicateHandler.ts:62-77` | duplicates per analysis, and how many were distinct targets |
| 14 | Failure reason from message text. **Replaced by a typed field (L18)** | `BatchApplyOrchestrator.helpers.ts:51-70` | replaced by typed results; no measurement needed |
| 15 | Diagnostic read by body-wide anchor search | `SuggestionTextRangeLocator.ts:177-205` | it reported unrelated paragraphs for both drift failures (L1) |
| 16 | One `Word.run` per suggestion, end-first order | `BatchApplyOrchestrator.ts:11-15` | host check: do ranges survive sibling mutations (H2) |
| 17 | Text fallback in navigation (**its plain-string form deleted, L17**: no caller) | `docs/architecture.md:458-462` | how often navigation reaches it |

Measurement needs two things, both proposed and not built:

- Counters. Each apply reports which path produced its range and which branches ran. The observability adapter already logs most of them to the console (`src/adapters/observability/ConsoleApplySuggestionObservabilityAdapter.ts`); they need to be counted per run.
- A replay corpus. Past analyses with all their suggestions are already stored (the hub keeps each analysis; the review ledger keeps each suggestion: `src/domain/review/ReviewLedger.types.ts`). Replaying them against a pristine **copy** of the manuscript gives the same input before and after every change. This is also the differential test S3 asks for: a change is acceptable only if every suggestion that applied before still applies, on the same text, or is reclassified on purpose.

## Measurements

### M1. Stored analyses, measured without Word (2026-12-10)

Instrument: `scripts/measure/addressingCorpus.mjs`, run on a copy of the hub's databases. The hub keeps the exact text each analysis sent and every suggestion it returned. The script matches them with the add-in's own code (`TextSearchCore`, `sortByContextPosition`, `DeduplicateHandler`) and joins the apply failures the add-in reported. It prints counts only.

Corpus: 20 analyses of 3 documents (2026-10-18 to 2026-12-10), 86,403 characters sent, 384 suggestions (342 tracked changes, 42 comments). One author, one manuscript family, one model setup: the numbers describe this use, not every use.

| Question | Result |
|---|---|
| Does the model return the context as it was sent? | 384 of 384 found by exact comparison. No whitespace, quote or diacritic difference in any. |
| Is the context unique in the sent text? | 384 of 384 occur once. |
| Is the anchor unique in its context? | 382 once; 2 repeat (twice, three times). Both were applied, to the first occurrence. |
| Longer than Word's 256-character search limit? | 1 context, 1 anchor. |
| Anchor equal to its whole context? | 18 (4.7%). |
| Context over more than one paragraph? | 3; in 2 of them the anchor itself crosses the break. |
| Would pure, exact addressing place it in one spot? | 380 (99.0%). The other 4: 2 repeated anchors, 2 anchors across a paragraph break. |
| Does an anchor applied earlier in the batch sit in its context (today's order)? | 61 (15.9%): 42 fully inside a one-paragraph context, 13 across the context's edge, 5 over the pending anchor, 1 in a multi-paragraph context. |
| Do two suggestions' anchors overlap? | 10 suggestions (2.6%). |
| Dropped by deduplication? | 0. |
| Dropped by the hub as unplaceable? | 0. |

Apply failures, for the 282 suggestions analyzed since failures are reported (2026-12-07): 17 failed (6.0%).

| Earlier anchor in the context | Applied | Failed |
|---|---|---|
| none | 230 | 3 |
| fully inside (the shape the context rebase handles) | 30 | 0 |
| across the context's edge | 3 | 9 |
| over the pending anchor | 0 | 4 |
| multi-paragraph context | 0 | 1 |
| not addressable (repeated anchor) | 2 | 0 |

The 3 failures with no earlier anchor: the 259-character anchor, one anchor across a paragraph break, and one with no cause visible in the text.

What M1 decides:

- **The model does not drift; the add-in does.** Every context is an exact substring of what was sent. The fuzzy matching (rows 1, 2, 4) therefore bridges the gap between the sent text and Word's text, a gap the read boundary creates. With a faithful snapshot, addressing can be exact comparison and nothing else. This answers Judge B's question on model drift for this corpus: 0 of 384.
- **Row 8 (context rebase) serves.** 30 of 30 suggestions in its shape applied. That they needed it is inferred (an earlier change sat in their context), not observed; M2 must confirm which context matched. It stays until the path that makes it unnecessary replaces it.
- **Drift is the failure.** 14 of 17 failures (82%) have an earlier-applied anchor in a shape the rebase refuses. They are the price of searching for a description in text the batch already changed (root cause 2).
- **Row 13 (deduplication) did nothing** in 384 suggestions. Not yet proof it can go: the hub may guarantee it, which must be checked first.
- **Rows 3 and 5** matter rarely by count (1 long context) and always fail when they do (root cause 1).
- **D1 and D3 are small**: overlapping anchors 2.6%, anchors across paragraphs 0.5%.
- **Expected effect of the target design, as an estimate from this corpus**: 99.0% addressed exactly; the batch order stops mattering because targets are fixed before any change; the conflicts left are overlapping anchors (2.6%, D1), repeated anchors (0.5%) and anchors across paragraphs (0.5%, D3), each with a stated reason.

Not measured by M1 (needs Word, M2): which search attempt resolves a locate in Word (rows 1, 2, 4), how often the locator widens to the paragraph (row 5), wrapper reuse and older-artifact branches (rows 9, 11), which replace-range candidate wins (row 10), the guard (row 12), navigation fallback (row 17), and H1 to H6.

### M2. Replay in Word (2026-12-10)

Question: in Word, which branch places each suggestion, and does replaying the corpus reproduce the reported failures?

Method:

- The lab probe `replay` (`reject-word-testing/src/taskpane/replayProbe.ts`) takes the same corpus as M1 (`addressingCorpus.mjs <dir> --export`). For each analysis it replaces the body of a scratch document with the text that was sent and applies the suggestions through `WordAdapter.applySuggestions`, the add-in's real path. No copy of the manuscript is opened and no model is called. The probe refuses to run in any document that is not the lab's sideload file or empty.
- Nothing in the add-in changes for it. The probe wraps the default text locator at runtime to record every Word search and reads the branches the apply path already logs to the console.
- Limits: the scratch document has the analysed text only, with no formatting, fields, earlier tracked changes, comments or earlier Stylistic artifacts, and it is small. So times say nothing about the real manuscript, and branches that depend on earlier artifacts (rows 9 reuse, 11) cannot fire. Comments are not inserted. The guard (row 12) and navigation (row 17) are other flows.

Run: 384 suggestions in 82 s, 1,197 Word searches (3.1 per suggestion). 367 applied, 17 failed.

Does the replay match reality? 15 of the 17 reported failures fail again, with the same message. The 2 that do not are the ones that depended on the document's state ("Anchor cubierto por un Content Control existente", `GeneralException`). 2 suggestions fail in the replay and applied in reality; both are drift shapes (one across the context's edge, one over the pending anchor). So the replay is a faithful stand-in for the drift failures and blind to state the scratch document does not have.

How each context was found, against M1's prediction:

| M1: earlier anchor in the context | Exact search | Context rebase | Scan | Not found |
|---|---|---|---|---|
| none (321) | 318 | | 3 (1 then failed) | |
| fully inside (42) | 7 | 35 | | |
| across the context's edge (13) | 3 | | | 10 |
| over the pending anchor (5) | | | | 5 |
| multi-paragraph context (1) | | | | 1 |
| repeated anchor (2) | 2 | | | |

Which branches ran:

| Row | Mechanism | Result |
|---|---|---|
| 1 | Relaxed search (`ignorePunct`, `ignoreSpace`) | issued 61 times, found nothing 61 times |
| 2 | Whitespace-insensitive scan | entered on every miss (it loads the whole body text each time); placed 5 searches in 5 suggestions: 3 whose context or anchor holds the paragraph break and tab the read boundary adds, 1 anchor that begins and ends with a space (Word's exact search found nothing; the scan placed a 1-character range for a 3-character anchor, and the apply reported success), and the 259-character one |
| 3 | Prefix shortening | once, for the 259-character anchor, which then failed |
| 4 | First-alphanumeric retry | never |
| 5 | Paragraph expansion | once (the 259-character one); retry-in-paragraph never |
| 8 | Context rebase | tried 36 times, placed 35 (9.1% of all suggestions) |
| 9 | In-wrapper anchor re-search | ran for all 328 tracked changes, always in a wrapper just created; reuse never happened in a clean document |
| 10 | Replace-range resolver | first candidate (`mutationRange`) 323 of 323; the wrapper and paragraph candidates never used |

Word returned more than one match for an anchor 5 times, always taking the first: the 2 repeated anchors of M1 (applied) and 3 anchors searched after their context was lost (failed).

What M2 decides:

- **M1's classification predicts Word.** Every suggestion with an earlier change in a refused shape that altered its text fails; every suggestion in the rebase shape applies.
- **Row 8 serves**: 35 suggestions placed. It stays until addressing makes it unnecessary.
- **Rows 1 and 4 did nothing** in 384 suggestions. They are the first candidates for P1.
- **Row 2 exists for the read boundary's own characters** (and Word's 256 limit). Its one other use produced a wrong extent reported as success, which is root cause 1 in a case that "works".
- **Row 3 only delays a failure** and leaves a wrapper behind (F4).
- **Row 10's second and third candidates never ran**, with the caveat that the scratch document has no formatting.
- Not answered: rows 9 (reuse), 11, 12, 16, 17 and H1 to H6. Rows 1, 4 and 10 should be confirmed on text with real formatting before deletion: the same replay can run on one of the author's own old copies in `.ignore/docxs/`, limited to analyses whose contexts are still there.

### M3. Replay on a copy of the manuscript (2026-12-10)

Question: do M2's results hold in a real document, and are rows 1, 4 and 10 still unused there?

Method:

- One of the author's own old copies of the manuscript (30 April 2026; 1.28 million characters, 44 content controls left by earlier Stylistic use, fields, hyperlinks, 7,113 tab characters) was copied to the session's scratch folder and opened in a Word process of its own. The copy in `.ignore/docxs/` was only read (same hash before and after); the original manuscript was not involved. The scratch copy and every sideload file were deleted afterwards.
- Probe mode `replay-in-place`: each analysis is applied where its text is, through `WordAdapter.applySuggestions`. Afterwards the probe deletes the content controls it created and rejects the tracked changes, then compares the body text with the text before. It runs only in the lab's sideload file, refuses a document that already has tracked changes, and skips an analysis when any of its contexts is missing (compared without whitespace), because a partial batch is not the same run.
- Limits: 5 of the 20 analyses were skipped because their text is not in this copy. Comments are not inserted. No analysed passage crosses a change of character formatting: 237 of the 319 contexts span more than one run, none spans italic, bold or another character format (the copy has 178 italic runs, none in these passages). So this run says nothing about searches across a formatting change; the corpus holds no such case.

Run: 15 analyses, 319 suggestions (285 tracked changes, 34 comment-only) in 310 s, 988 Word searches (3.1 per suggestion). 302 applied, 17 failed. The body text was equal to the text before after each of the 15 analyses.

Does it match reality? 16 of the 17 reported failures belong to these analyses, and all 16 fail again in the same way. That includes the `GeneralException` that M2 could not reproduce: it is a tracked replace whose anchor crosses a paragraph break, so it depends on the document's real paragraphs, not on leftover state. The 17th ("Anchor cubierto por un Content Control existente") is in a skipped analysis. One suggestion fails here and applied in reality (an earlier change across its context's edge).

How each context was found:

| M1: earlier anchor in the context | Exact search | Context rebase | Scan | Not found |
|---|---|---|---|---|
| none (267) | 265 | | 2 (both then failed) | |
| fully inside (34) | 7 | 27 | | |
| across the context's edge (12) | 2 | | | 10 |
| over the pending anchor (4) | | | | 4 |
| multi-paragraph context (1) | | | | 1 |
| repeated anchor (1) | 1 | | | |

Which branches ran:

| Row | Mechanism | Result |
|---|---|---|
| 1 | Relaxed search (`ignorePunct`, `ignoreSpace`) | issued 49 times, found nothing 49 times |
| 2 | Whitespace-insensitive scan | entered on 49 misses; placed 6 searches in 4 suggestions, none of them correct: two cross-paragraph texts (one ends in `GeneralException`, one in "anchor no encontrado"), the 259-character anchor (failed) and the space-edged 3-character anchor (a 1-character range, reported as success) |
| 3 | Prefix shortening | once, for the 259-character anchor: Word was asked for an 11-character and then a 1-character prefix; it failed |
| 4 | First-alphanumeric retry | never |
| 5 | Paragraph expansion | once |
| 8 | Context rebase | tried 27 times, placed 27 |
| 9 | In-wrapper anchor re-search | wrapper created 271 of 271 times; reuse never happened (the copy's existing controls are not under these anchors) |
| 10 | Replace-range resolver | first candidate (`mutationRange`) 268 of 268 |

After a context was lost, the anchor alone was searched in the whole body and matched 137 and 26 times in two cases; both were refused as ambiguous.

Cost: 0.97 s per suggestion against 0.21 s in the scratch document. Every miss loads the text of the whole body.

What M3 decides:

- **The replay is faithful.** On a real copy, every reported failure in reach fails again for the same reason.
- **Rows 1 and 4 did nothing** in a real document either. Their deletion is backed by two runs; the untested case is a search across a formatting change, for which the corpus has no example.
- **Row 10's extra candidates never ran** in a real document.
- **Rows 2 and 3 placed nothing correctly.** M2's two cross-paragraph successes came from the scratch body, which had no tab at the start of a paragraph; in the real copy both cross-paragraph suggestions fail, as they did for the author. Today a suggestion whose text crosses a paragraph does not work, with or without the scan.
- **Row 8 serves** here too: 27 placed out of 27 tried.
- Still not answered: rows 9 (reuse), 11, 12, 16, 17 and H1 to H6.

### M4. Before and after deleting rows 1, 4 and 10's unused candidates (2026-12-10)

Question: does the apply path do anything different without them?

Method: M2 (scratch document) and M3 (copy of the manuscript) were each run twice on the same corpus and the same copy, once on the code before the deletion and once after. The probe also records a hash of the body text after each analysis is applied. Compared per suggestion: outcome, failure reason and message, every locate call and whether it found a range; per analysis: the resulting text.

| | Scratch document | Copy of the manuscript |
|---|---|---|
| Suggestions | 384 | 319 |
| Applied / failed, before | 367 / 17 | 302 / 17 |
| Applied / failed, after | 367 / 17 | 302 / 17 |
| Suggestions whose outcome or failure message changed | 0 | 0 |
| Locate calls whose result changed | 0 of 1,132 | 0 of 936 |
| Analyses whose resulting text changed | 0 of 20 | 0 of 15 |
| Word searches, before → after | 1,197 → 1,136 | 988 → 939 |

The only difference is the searches that are no longer issued: the 61 and 49 relaxed ones.

Why row 1 was there: commit `c2907b3` (27 March 2026) added it "for Spanish special characters", on the claim that Word's exact search missed text with em dashes, `¡`, `¿` and `…`. In the scratch run the exact search found 143 texts with an em dash, 62 with an inverted mark and 18 with the ellipsis character. Every exact miss of such text was also a relaxed miss.

Navigation (row 17) uses the same locator through the same context-then-anchor path, with the same texts, so the relaxed search could not find there what it never found here. Navigation itself was not run.

Limits: one host (Word for Windows desktop, this machine's build). Row 10's other candidates existed for a range that Word returns holding both sides of a replace; it did not happen in 591 replaces. If a host does that, the apply now fails with "No se pudo aislar el texto insertado de la sugerencia" instead of searching for another range. No analysed text crossed a change of character formatting.

### M5. Before and after deleting rows 2 and 3 (2026-12-10)

Question: what does the apply path lose and gain without the scan and the prefix shortening?

Method: as M4, on the same corpus (20 analyses, 384 suggestions) and a scratch copy of the same old copy of the manuscript (same hash before and after; all scratch data deleted afterwards). Three code states were run in both documents:

- before: `01e8e7f`;
- full deletion: `locate` is one exact Word search and nothing else (written as `0604d50` on a local branch, landed as `b53da4a` in L14; validated: `bun run validate` exit 0, `bun run test` 96 files, 770 of 770);
- only row 3: the scan stays, and a slice longer than Word's limit is not found (measured only, no tests written).

| | Scratch document | Copy of the manuscript |
|---|---|---|
| Suggestions | 384 | 319 |
| Applied / failed, before | 367 / 17 | 302 / 17 |
| Applied / failed, full deletion | 364 / 20 | 301 / 18 |
| Applied / failed, only row 3 | 367 / 17 | 302 / 17 |
| Outcome or message changed, full deletion | 4 | 3 |
| Outcome or message changed, only row 3 | 1 | 1 |
| Analyses whose resulting text changed, full deletion | 2 of 20 | 1 of 15 |
| Analyses whose resulting text changed, only row 3 | 0 of 20 | 0 of 15 |
| Reads of the whole body text, before → full deletion | 61 → 0 | 49 → 0 |
| Word searches, before → full deletion | 1,136 → 1,130 | 939 → 935 |

The undo restored the body text of the copy 15 of 15 times in each of the three runs.

The suggestions that change under the full deletion:

| Suggestion | Shape | Before | Full deletion |
|---|---|---|---|
| `aec7a38e` (scratch run only: its analysis is not in the copy) | the context runs into the next paragraph; the anchor sits inside one paragraph | applied, correctly: the scan found the context | "Anchor no encontrado en el contexto" |
| `3c6f9861` | comment-only; the anchor crosses two paragraph breaks | scratch: applied; copy: `GeneralException` | not found, in both |
| `09525ac7` | the anchor is a comma and two spaces; Word's exact search finds it in the context and does not find it inside the wrapper just created around it | the scan returned 1 of its 3 characters and the apply reported success | "No se pudo re-localizar el anchor dentro del wrapper operacional" |
| `e838ba27` | 259 characters, context equal to anchor | a wrapper was created on a prefix, then "No se pudo re-localizar el anchor…" | not found; no wrapper is created |

`656ac4d0` fails the same way in every run; only its diagnostic anchor search changes. "Only row 3" changes `e838ba27` alone, as above.

What M5 decides:

- **Row 3 serves nothing.** Removing it alone changes one failure into an earlier, cleaner one. Word does not return the 259-character text (the log does not tell whether it rejected the search, which the adapter catches, or found nothing), and the rest of the batch runs as before.
- **Row 2 has one correct use.** The read boundary writes a paragraph break as two line feeds (plus the paragraph's tab); Word has a paragraph mark there. A context that crosses a break is therefore never found by the exact search, and the scan is what finds it. 3 of the 384 contexts cross a break. In 1 the anchor stays inside one paragraph, and that suggestion applies today (it is not among the 17 reported failures). Without the scan it is not found.
- **Row 2 has one harmful use**: `09525ac7`, a wrong extent reported as success. 2 of the 384 anchors begin or end with whitespace.
- **M3's "rows 2 and 3 placed nothing correctly" was true of the copy only.** The copy does not hold `aec7a38e`'s analysis. The scratch run did, and M2 counted it among the scan's placements without separating it from the two whose anchor also crosses the break.
- **Row 5 did not fire** once row 3 was gone, in either candidate: its only trigger in the corpus was the shortened match of the 259-character text.
- The limits of M4 apply: one host, and no analysed text crosses a change of character formatting.

### M6. Before and after deleting row 5 and the statically dead code (2026-12-10)

Question: does anything change without the paragraph expansion, the retry in the paragraph, and the code no caller reaches?

Method: as M5, same corpus and same scratch copy (same hash before and after). Before: `06e147a`. After: the working tree committed in L17 (`bun run validate` exit 0; `bun run test` 96 files, 765 of 765).

| | Scratch document | Copy of the manuscript |
|---|---|---|
| Suggestions | 384 | 319 |
| Applied / failed, before | 364 / 20 | 301 / 18 |
| Applied / failed, after | 364 / 20 | 301 / 18 |
| Outcome or message changed | 0 | 0 |
| Locate sequence changed | 0 of 1,130 locate calls | 0 of 935 |
| Analyses whose resulting text changed | 0 of 20 | 0 of 15 |
| Undo restored the body text | not applicable | 15 of 15, before and after |

The only console difference is the per-apply log line of the expansion decision (365 and 302 lines before, none after).

Static evidence for the rest, which no replay can exercise:

- Plain-string navigation: the one caller (`ResultsPanelStore.ts`) passes a suggestion; `plain-text-not-found` had no other producer.
- The text locator handed to the resolve path: stored by `SuggestionResolutionObserver` and never read.
- Bare `chunkN-M` tags: no writer in the code today: every tag written carries a `stylistic` prefix (the handling of the bare form arrived in `aee0709`, 2026-03-27); 27 old copies of the manuscript in `.ignore/docxs/` hold 2,653 content-control tags and none has that shape (1,191 `stylistic:track-change`, 1,079 operational wrappers, 130 `stylistic:comment-only`, 253 from other tools).
- Failure strings: "texto original no encontrado" and "cc existente" have no producer; every producer of "anchor no encontrado" also sets `locateFailure`, which is read first.
- Unused exports: `getDeletedSideLocator`, `getOperationalAnchorLocator` (referenced by one test only), all of `ResolutionObservationContext.ts` and its types (no importer), `ParentOperationalContentControl`.

What M6 decides: all of it was dead weight on this corpus and host. The limits of M4 apply, and navigation has still not been run in Word.

### M7. Row 9 deleted and restored; rows 12 and 13 counted (2026-12-10)

Question: is the in-wrapper anchor search still needed now that the wrapper is always created on the range just located?

Method: as M6, with one addition to the lab: after each analysis the replay records the structure the apply left (every content control of the analysis with its text, the control around it and the tracked changes inside it, plus every tracked change of the body). Before: `3d3caf2`. Candidate: the located range is changed directly and the in-wrapper search is gone.

| | Scratch document | Copy of the manuscript |
|---|---|---|
| Applied / failed, before | 364 / 20 | 301 / 18 |
| Applied / failed, candidate | 365 / 19 | 302 / 17 |
| Word searches, before → candidate | 1,130 → 804 | 935 → 665 |
| Seconds spent in apply, before → candidate | 68 → 55 | 276 → 258 |
| Suggestions whose outcome changed | 1 (`09525ac7`) | 1 (`09525ac7`) |
| Analyses whose structure changed, reproducibly | 1 of 20 | 1 of 15 |

The one suggestion: `09525ac7`, whose anchor is a comma and two spaces. Word wraps only the comma: the wrapper it creates holds 1 of the 3 characters. Today the search inside the wrapper does not find the anchor and the apply fails. In the candidate the apply succeeds and the text is the one suggested, but the deletion of the two spaces is a tracked change outside the wrapper, where accept and reject from the card do not act.

A first candidate run on the scratch document also showed two analyses with a `Formatted` tracked change on an unrelated paragraph and one `Added` change missing from its wrapper's list. A second run of the same code did not show them, so they are noise of the host and not an effect of the change. One run is therefore not enough to read a structure difference.

What M7 decides for row 9:

- **The search is what keeps a change inside its wrapper when Word wraps less than the anchor.** Nothing else checks that. It stays, written plainly (the unreachable fallback and the constant log line are gone), with the test it never had.
- It costs 29% of the Word searches of an apply. An exact binding (I3) would give the same guarantee without it.
- 2 of 384 anchors begin or end with whitespace.

Counted on the stored analyses, without Word, for rows 12 and 13 (each stored analysis is one chunk; the largest text is 12,283 characters against a chunk size of 100,000):

- Row 13: no analysis holds two suggestions with the same `context:anchor` key (0 of 384). Two suggestions share an anchor text with different contexts; the key keeps both.
- Row 12: one text was analysed twice, 13 hours apart (`57f90ad6`, `76ab632c`): 11 of the second run's suggestions repeat an anchor and context of the first, 10 with the same proposal. That is the case the guard exists for. In the same order of arrival, 11 other suggestions (2.9%) carry an anchor text that an earlier analysis of the same document used with a different context (anchors of 4 to 17 characters). If the earlier ones are still pending, the guard drops those 11 valid suggestions, and says so only in the console.
- Neither is deleted: the corpus has no multi-chunk run and no re-analysis with pending artifacts in Word, and what counts as "the same suggestion" is Q5 and Q6.

### M8. Host checks H1 to H6 (2026-12-10)

Method: a lab probe (`reject-word-testing/src/taskpane/hostChecksProbe.ts`, uncommitted there) run in Word on a scratch copy of the same old copy of the manuscript (1,282,810 characters, 11,443 paragraphs, no tracked changes of its own; same hash before and after; scratch data deleted). The probe writes tracked changes, content controls, one table and one footnote, and takes them back. Eleven runs, each a new Word session; every line below was identical in every run that produced it, except the paragraph ids. One host, one document.

| | Asked | Observed |
|---|---|---|
| H1 | `uniqueLocalId`: available, affordable, stable | Every paragraph has one, all distinct. Loading the ids of the whole body takes about 250 ms, the texts about 660 ms, both about 770 ms. The id of a paragraph is the same after a tracked change inside it and after a content control is inserted in it, and `getParagraphByUniqueLocalId` returns that paragraph. **The ids of the same file differ in every session.** |
| H2 | Ranges taken before sibling mutations | In one `Word.run`, ranges found before a change keep their text when a later or an earlier sibling in the same paragraph is replaced, and after one of them is wrapped in a control. A replace through the range held from before the wrap lands inside the control. |
| H2 (extent) | What a control wraps | A range that ends with a space is wrapped without that space: the control holds 6 of 7 characters, and the text is then not found inside it. A leading space is kept. This is the case M7 found in the corpus. |
| H3 | `Range.expandTo` | In a clean paragraph the span from a head piece to a tail piece is exactly the slice of the paragraph text. Across a tracked replace its `text` holds both the inserted and the deleted side; `getReviewedText("Current")` and `("Original")` are exactly the current and the original slice. |
| H4 | Text of a paragraph with a pending tracked replace | `Paragraph.text` and `Body.text` hold **both** sides, the inserted text and the deleted text. `getReviewedText("Current")` holds only the inserted side; `("Original")` equals the text before the change. |
| H5 | What the body's paragraphs include | The paragraphs of table cells are among them (`tableNestingLevel` 1), and their text is in `Body.text` and found by `Body.search`. The text of a footnote is in none of the three. Text boxes were not checked. The copy itself has no table and no footnote: both were inserted by the probe. |
| H6 | Search inside a paragraph against its text | For 5 short texts in 150 paragraphs (914 occurrences) the search returns as many hits as the text has occurrences, each hit reads exactly the text searched, and the hits come in document order (28 of 28 pairs). In a paragraph with a pending tracked replace the search finds the deleted text and the inserted text, both: its domain is `Paragraph.text`, not the reviewed reading. |

Found on the way (H7): **a per-range list of tracked changes omits insertions that have a tracked change before them in the document.** Three replaces were made in one paragraph, each in the add-in's own order of calls (hidden wrapper, sync, anchor found inside it, replace, sync, hidden control around the inserted text). Read in a later run, the body lists all nine changes. `getTrackedChanges()` on the first wrapper of the document lists its insertion and its deletion; on the second and the third it lists only the deletion, and on their inner controls nothing, although the text of each control holds the inserted text. The order of creation does not matter (start first, end first and mixed read the same afterwards), nor whether the inserted texts are equal, nor whether the change went through a held range or one found again. Applied end first, each wrapper does list its insertion at the moment it is created, because nothing precedes it yet. The same rule explains the "noise" of M7 (a stray `Formatted` change earlier in the document made one insertion drop out of its wrapper's list) and the totals of its snapshots (733 changes listed inside 690 controls).

What M8 decides:

- H1: a paragraph key exists and is cheap, for one session. A snapshot cannot outlive the session that took it (Q1).
- H2: binding several targets of a paragraph before changing any is possible (Q4). What a control wraps must be checked against the anchor: the rule "Word drops a trailing space" is what row 9 guards today.
- H3, H4 and H6: Word's search and `text` work on the raw text, with both sides of every pending change. The reviewed readings are exact. A snapshot has to pick one reading and say so (Q3, D2).
- H5: table paragraphs are inside the scope already; footnotes are outside it.
- H7 is new and is not a design choice: any code that reads the inserted side through `range.getTrackedChanges()` sees it only for the first change of the document. The operation is not affected the same way: `rejectAll()` on the list of the second wrapper removed all of its changes from the body, the unlisted insertion included (one case; the wrapper went too, because its own insertion is a tracked change; `acceptAll()` was not reached). That is how the resolve path works today: it takes `wrapper.getRange().getTrackedChanges()` and calls `acceptAll()` or `rejectAll()` on it (`SuggestionResolutionObserver.ts`, `ResolveSuggestionOperationalExecutor.ts`). What it counts or inspects from that list is where H7 bites; that was not examined.
- Not checked: text boxes, other hosts (Word on the web, Mac), a document with tables or footnotes of its own.

### M9. Paragraph edits as tracked changes (2026-12-10)

Asked by the user's objection to D3 (L24): can Word join two paragraphs, move a piece to the previous one, and split one, as tracked changes that reject takes back? Method: lab probe `runParagraphEditsProbe` (autorun action `paragraph-edits`, uncommitted in `reject-word-testing`), on the scratch copy of M8, change tracking on. Two runs, two Word sessions, identical line by line. One host, one document.

| Edit | Without a content control | With the range wrapped first (what the add-in does) |
|---|---|---|
| Replace a span that crosses the break (join) | Works: `Added` + `Deleted`; reject restores the body; accept leaves one paragraph fewer | `insertContentControl` throws `GeneralException` |
| Delete what lies between the two paragraphs (join) | Works: one `Deleted`; reject restores; accept joins | `GeneralException` on the wrap |
| A content control over a span that crosses the break | | `GeneralException`. This is the failure of the two cross-paragraph suggestions of M3 |
| Move the head of a paragraph to the end of the previous one (insert there, delete here) | Works: `Added` + `Deleted`; reject restores | Works (the control holds only the deleted piece; the insertion is outside it) |
| Split: insert `"\n"` or `"\r"` after a word | Works: one paragraph more, one `Added` of length 1; reject restores; accept keeps the split | The body ends with 3 paragraphs more, and deleting the control plus reject does **not** restore it |
| Split with `insertParagraph("", "After")` | Adds two paragraphs (an empty one between): not the edit wanted | same damage as above |
| `insertBreak(line)` | A line break inside the paragraph, not a split | same damage as above |

What M9 decides:

- Word can do the three edits as tracked changes, and reject and accept behave as an author expects.
- What cannot hold them is the add-in's artifact: one content control around the anchor. A control cannot cross a paragraph break, and a paragraph break inserted next to a wrapped range damages the document in a way the probe's undo did not repair.
- So D3 is not "a search problem": supporting these suggestions means an identity for a suggestion that is not one control around its anchor (I4), for these cases at least.
- Not measured: how the model expresses such suggestions today (the corpus has 2 anchors across a break and no count of suggested texts that hold a break), comments on such a change, other hosts.

### M10. Snapshot checks and the replay of the new design (2026-12-10)

Lab probe `snapshot-checks` on the copy of the manuscript (one run, 118 s):

- `Paragraph.getReviewedText("Current")` is slow: 50 paragraphs 4.4 s, 200 paragraphs 23.2 s, 800 paragraphs 66.7 s (about 90 to 115 ms each). Its value ends with `\r`. Loading the five paragraph fields of the whole body (11,443 paragraphs) takes 1.3 to 1.7 s.
- `Body.getReviewedText("Current")` takes 0.9 s, but its `\r` pieces align with only 8,102 of the 11,443 paragraphs, so it cannot stand in for the per-paragraph reading.
- The paragraphs of a range are whole paragraphs with the same keys as the body's.
- Inserting a paragraph after one, deleting it, or a tracked deletion of the next paragraph keeps the neighbours' keys except one adjacent paragraph, which gets a new key (`getParagraphByUniqueLocalId` then answers `ItemNotFound`).
- In a paragraph with a pending replace, a search of the replaced word returns two hits; the one inside deleted text reads empty in the current reading. Keeping the hits whose current reading equals the searched text gives exactly the occurrences of the current reading.

What it decides (refinements of S5, S7 and S8):

- The snapshot reads `paragraph.text` and takes the reviewed reading (mark removed) only for the paragraphs that have pending tracked changes; `SnapshotParagraph.pendingChanges` records which reading it holds, and binding compares and reads hits with that same reading.
- A paragraph whose key is gone is reported as changed (`paragraph-changed`), like one whose text differs.
- Row 9 (in-wrapper anchor search) is replaced by one exact rule: the operational wrapper must hold the target text; otherwise a wrapper this apply created is removed and the suggestion fails. The change is then made through the bound range, which also covers targets longer than 255 characters.

Replay of the 384 stored suggestions with the new flow (snapshot, address, bind and apply per paragraph), same corpus and documents as M7:

| | M7 baseline | New design |
|---|---|---|
| Scratch document: applied / failed | 364 / 20 | **374 / 10** |
| Copy of the manuscript: applied / failed (5 of 20 analyses skipped, as before) | 301 / 18 | **311 / 8** |
| Copy of the manuscript: undo restored every analysis | yes | yes |

The ten that are not applied, each with its reason: 5 `conflict` (overlap an earlier suggestion of the same text), 2 `ambiguous` (anchor two or three times inside its context), 2 `unsupported-paragraph-edit` (anchor crosses a paragraph break; second stage, D3), 1 `command-error` (target `,  ` ends in spaces, Word wraps less than the target; H2). On the copy, two of those ten are in skipped analyses. The comparison with M7 is by count and by reason: the per-suggestion log of the baseline was not kept, so it is not known by id which of these ten the old flow applied. The five conflicts are the likely ones, since the old flow could apply a suggestion on text another had just changed; refusing them is D1. The scratch replay took 66 s and the one on the copy 333 s, of which each whole-body snapshot read is 1.4 to 1.7 s. On the copy the derived analysis text contains the stored analysed text of all 14 replayed analyses byte for byte.

Offline, `scripts/measure/addressingCorpus.mjs` (now the real `addressSuggestions` over the stored texts) addresses 375 and refuses the same 9; the one extra failure in Word is the wrapper case.

## Target design

One principle: **the location is fixed once, against text that does not change; Word is then asked only for exact things.** Matching model text to document text is still text matching. The difference is that it happens once, in pure code, against an immutable snapshot, where a second match is visible.

- I1. Snapshot. Reading records the paragraphs: a key and the exact text of each. The analysis text is derived from that record. The snapshot lives in memory for the analysis; it is not persisted.
- I2. Address before mutation. Pure code finds each suggestion in the snapshot and produces an address (paragraph key, offset, length), or rejects it with a typed reason. Ordering, overlap and ambiguity are decided from addresses.
- I3. Exact binding. The Word adapter turns an address into a range that is exactly the target, verified by its text, or returns a typed failure. No artifact is created before that.
- I4 (already in place). After apply, identity is the artifact tag.

Under S4 the design replaces the locate path; it does not sit beside it. One apply entry point, one way to locate, no fallback chain. Whatever the measurements show is still needed is rebuilt inside this design as one explicit rule, not kept as a branch.

### Open design questions

The judges confirmed these gaps in revision 1. None has an answer yet; each needs evidence or a decision before the design is ready.

- Q1. Paragraph key. `Paragraph.uniqueLocalId` with `Document.getParagraphByUniqueLocalId` (WordApi 1.6, already required: `manifest.xml:11`) is valid for the current session only and "requires an active Microsoft 365 subscription". Analysis is asynchronous and can be retried later (F14). The design must say what happens to an analysis whose snapshot is gone: the simple answer is that it cannot be applied and must be run again.
- Q2. Staleness. Checking the whole paragraph against the snapshot rejects a suggestion when the author edited anywhere in that paragraph during the analysis. Today that suggestion applies. This is a behavior change to decide knowingly, with a count of how often it happens.
- Q3. Occurrence. Picking the n-th match assumes Word's search returns the same occurrences, in the same order, as the snapshot text. Field-code characters and tracked deletions in the paragraph text may break that. If it cannot be made exact, a repeated anchor is `ambiguous`.
- Q4. One `Word.run` per paragraph. Binding every target of a paragraph before mutating any needs them in one run. That changes failure isolation and progress reporting, and depends on H2.
- Q5. The re-analysis guard. Pending artifacts live in the document; a new snapshot has to learn which spans they cover from the content controls themselves, not from text.
- Q6. Deduplication by address instead of text.
- Q7. After the mutation. The inserted side is found by text today (F15). Either the host gives an exact range or this stage needs its own exact rule.
- Q8. Subtypes: formatting (markdown in `suggestedText`), delete-only (empty mutation range), comment-only, and insert-only (rejected today).
- Q9. Selections: the analysis covers whole paragraphs, so the snapshot must record what was in scope.
- Q10. Navigation: keep one text fallback for entries with no artifact, or report that the suggestion is no longer in the document.

### Host assumptions

Checked in M8 on one host (2026-12-10); the answers are there. H7 was found by those checks.

- H1. `uniqueLocalId` is available in the author's Word, loads for every paragraph of a large body at acceptable cost, and stays stable through tracked changes inside the paragraph.
- H2. Inside one `Word.run`, ranges obtained before a sibling mutation in the same paragraph stay valid, also after `insertContentControl` wraps one of them.
- H3. `Range.expandTo` yields the exact span between a head and a tail piece, also across existing tracked changes.
- H4. What `Paragraph.text` returns at read time for a paragraph with pending tracked changes (F9), and what `getReviewedText("Current")` returns.
- H5. Whether body paragraphs include table, footnote and text-box paragraphs.
- H6. Whether Word's search inside a paragraph returns occurrences that match the paragraph text one to one (Q3).
- H7 (found in M8). `Range.getTrackedChanges()` lists an insertion only when no tracked change precedes it in the document. Anything that looks for the inserted side of a suggestion through the changes of a range depends on this.

### Alternatives considered

- Exact-extent locate only. Fixes root cause 1 and nothing of root cause 2. It is the first step, not the answer.
- Keep the locator and add a verification after it (exact extent, second-match check). Cheap, and it turns silent wrong targets into honest failures, but it adds a layer on top of the existing ones, which S4 rules out as an end state.
- Tag every target with a content control before mutating. Removes drift but keeps body-wide fuzzy search for the tagging pass and adds one artifact per suggestion.
- Character offsets into the document. The only API is `Document.getRange({ start, end })`, preview-only and absent from the installed types.
- Extend the rebase. Another compensation.
- Change the hub contract so the model returns a paragraph reference instead of retyping `context`. It would remove the fuzzy matching at its source and save output tokens, but needs prompt work and evaluation in the backend. Worth deciding after the measurements.
- Stricter hub validation (context in the part, anchor once in the context). As an exact check it would drop suggestions the add-in rescues today through normalization, so it is only acceptable if it uses the same normalization and its drop rate is measured first.

### Open product decisions

- D1. Two suggestions whose anchors overlap: apply the first and mark the second as a conflict, or drop the second. **Decided (L23): apply the first, mark the second as a conflict.**
- D2. Paragraphs with pending tracked changes at analysis time: send the current reading, skip them, or refuse suggestions that land there. **Decided (L22): send the current reading** (`getReviewedText("Current")`, exact per M8).
- D3. An anchor that crosses a paragraph break (as in 656ac4d0): unsupported with an honest message, or supported. **Decided (L25): second stage.** This design reports them as unsupported with an honest message; joining, moving and splitting paragraphs (M9) come in a later stage.
- D4. What the card says for a changed paragraph, an ambiguous target and a conflict, instead of "No encontrada". **Decided (L27): the four texts of L27, counted under "No aplicadas".**
- D5. Q2: accept that an edit during analysis invalidates the suggestions of that paragraph. **Decided (L26): yes, invalidate.**

## P3 design (revision 2, 2026-12-10)

What gets built. Every rule below comes from a measurement (M1 to M9) or a decision (L22 to L28). S5 to S12 are the specs of the P3 tasks.

- S5. **Snapshot.** Reading returns, next to the analysis text, a `DocumentSnapshot`: the paragraphs in scope (the selection's paragraphs, else the body's), each with `key` (`Paragraph.uniqueLocalId`), `text` (`getReviewedText("Current")`, L22) and `indented` (today's `shouldPrefixIndent`). The analysis text is derived from it in the domain and stays byte for byte what it is today: a `\t` before an indented paragraph that does not start with one, paragraphs joined with `\n\n`. The two fallbacks of the read (`selection.text`, `body.text`) are deleted. The snapshot lives in memory with the analysis (L28).
- S6. **Addressing** is one pure function, `addressSuggestions(snapshot, suggestions)`, returning the addressed suggestions (suggestion, `address` = paragraph key + offset + length in the paragraph's snapshot text, and `targetText` = that slice) and one failure per suggestion it refuses. Rules, in this order, for each suggestion in the order received:
  1. empty anchor → `command-error`, "Insert-only suggestions require anchor text" (today's behavior);
  2. a `track-change` whose `suggestedText` holds `\n` or `\r` → `unsupported-paragraph-edit` (L25, M9);
  3. the context is matched in the analysis text exactly, else ignoring whitespace (M1's rule): no match → `not-found`, stage `context`; more than one → `ambiguous`;
  4. the anchor is matched inside the matched context the same way: none → `not-found`, stage `anchor`; more than one → `ambiguous`;
  5. the anchor's span must lie inside the real text of one paragraph (not on the added tab or separator) → else `unsupported-paragraph-edit` (L25);
  6. a span that intersects the span of a suggestion addressed before it → `conflict` (L23).
- S7. **Binding** (Word adapter). One `Word.run` per paragraph that has addressed suggestions. In it: get the paragraph by key and read its current reading; if the paragraph is gone or its text differs from the snapshot, every suggestion of that paragraph fails with `paragraph-changed` (L26), nothing else is affected. Then every target of the paragraph is bound before any is changed (M8, H2): search `targetText` in the paragraph (case-sensitive), keep the hits whose own current reading equals `targetText` (drops hits inside deleted text, M8 H6), and take the n-th, n being the position of the address among the non-overlapping occurrences of `targetText` in the snapshot text. If the counts differ, or the address is not one of those occurrences, the suggestion fails with `ambiguous`. A `targetText` longer than 255 characters (Word's search limit) is bound as head piece + tail piece + `expandTo` (M8, H3) and must read exactly `targetText`. No content control is created before a target is bound.
- S8. **Apply.** After binding, each target of the paragraph is applied, last first, by the existing command body: parent control check, operational wrapper, which must hold exactly the target text or the suggestion fails and a wrapper created for it is removed (this replaces row 9; M10), tracked change, annotation control, deferred comment. The command no longer locates anything and no longer owns a `Word.run`. A comment-only suggestion whose target sits inside a Stylistic control fails with `covered-by-existing-cc` like a tracked change does (it no longer deletes that control).
- S9. **One entry point.** One domain function addresses and applies (`addressSuggestions`, then `IDocumentPort.applySuggestions(addressed)`), and merges both failure lists. The pipeline and the retry (F14) both call it; the retry uses the snapshot kept with the pending analysis.
- S10. **Deleted in the same change:** `DeduplicateHandler`, `GuardAppliedHandler`, `getAppliedOriginalTexts` and `WordAppliedSuggestionInspector` (rows 12, 13: an overlap is a conflict; a target under a pending artifact is refused by the parent-control check); context ordering, `rebasePendingContexts` and the mutation patch (rows 6, 8); `ApplySuggestionAnchorResolver`; the rebase and diagnosis branches of `SuggestionTextRangeLocator`, which stays only as navigation's read-only fallback for a card with no artifact (Q10).
- S11. **Reasons.** `SuggestionApplicationFailureReason` gains `paragraph-changed`, `ambiguous`, `conflict`, `unsupported-paragraph-edit`. Card texts (L27): `paragraph-changed` "El párrafo cambió. Vuelve a analizarlo."; `conflict` "En conflicto con otra sugerencia del mismo texto."; `ambiguous` "El texto aparece varias veces en el párrafo."; `unsupported-paragraph-edit` "Los cambios entre párrafos aún no se pueden aplicar.". The summary group that reads "No encontradas" counts every suggestion that was not applied and reads "No aplicadas". The hub's diagnostics contract is strict and does not change (row 15): `not-found`, `ambiguous` and `paragraph-changed` are reported as `not-found`; `conflict` and `unsupported-paragraph-edit` are not reported; `rebasedContext` and `observedTextUnavailable` are no longer sent.
- S12. **Proof.** `bun run validate` and `bun run test` pass; the replay of the 384 stored suggestions applies at least 364 on the scratch document and 301 on the copy, and every suggestion not applied carries one of the reasons above; whatever differs from M7's baseline is listed and explained.

Assumptions (mine, marked as such): the summary group is renamed rather than split; a real `not-found` keeps today's card text.

## Judgment Day

Target: revision 1, sha256 `7b6505a3fcc55976fe11c640c153127ff2bc7ee5e314b16bcc8f0ff3ed02b9d0`. Two blind read-only judges, same scope and criteria. Round 1 only; no severe finding, so no fix round.

```yaml
target_identity: 7b6505a3fcc55976fe11c640c153127ff2bc7ee5e314b16bcc8f0ff3ed02b9d0
round: 1
confirmed: []            # CRITICAL reported by both judges: none
suspect: []              # CRITICAL reported by one judge: none
contradictions: []
info:                    # WARNING / SUGGESTION
  both_judges:
    - address-level guard has no defined input (Q5)
    - DeduplicateHandler missing from the inventory (F13, Q6)
    - whole-paragraph staleness check is stricter than today's behavior (Q2, D5)
    - hub hardening would drop suggestions the add-in rescues today (Alternatives)
    - "no parallel mechanism" unsupported while the old locator stays for navigation (Q10)
    - bind-before-mutate needs one Word.run and changes isolation; unlisted assumption (Q4, H2)
    - occurrence-by-index is an unlisted host assumption (Q3, H6)
    - wrapper reuse and legacy tag branches undefined after retiring the re-search (F16)
    - selections are analyzed as whole paragraphs (F2, Q9)
    - F11 was not measured and existing measurements were not cited (F11)
  judge_a_only:
    - the context range is a proxy too, the normal path for long contexts (F4)
    - position hints were the same idea, half built; say why it stalled (F7)
  judge_b_only:
    - a second apply entry point bypasses the pipeline; snapshot lifetime undefined (F14, Q1)
    - the single root cause was overstated: locate contract and read boundary are two causes (Root causes)
    - "text never is the address" overstated: addressing is still text matching (Target design)
    - text search after the mutation is untouched by the design (F15, Q7)
    - subtypes and snapshot privacy not analyzed (Q8, I1)
    - staging bundled too much and had no differential test (Tasks, replay corpus)
fix_work_units: []
scoped_rejudgment: not_run
terminal_state: approved
skill_resolution: paths-injected (architecture skill read by both; debugging skill not read by either)
```

Parent spot checks: the second apply entry point (`TaskpaneAnalysisHandlers.ts:151-158`), the L14 record in `hub-analysis-adapter.md`, the measurements in `comment-layout-latency.md:52` and `:78`, and the context widening in `SuggestionTextRangeLocator.ts:120-131` all read as the judges said.

JUDGMENT: APPROVED ✅ — neither judge found a claim that is false or a direction that is wrong. Both found that the diagnosis holds and that the design of revision 1 was not ready to build: ten gaps confirmed by both. Revision 2 states them as open questions instead of answers.

## Tasks

Order follows S4: measure, clean, validate, then replace. Only the rows marked authorized may be worked on.

| ID | Stage | Depends on | Outcome | Status |
|---|---|---|---|---|
| P0 | Measure: counters per apply path and a replay corpus on a copy | — | a number for every row of the inventory | authorized (L4), inline; M1 done (L6), M2 done (L8), M3 done (L9); rows 9, 11, 12, 16, 17 unmeasured |
| P1 | Clean: delete what is proven unused (row 7 now; other rows as P0 shows), with their tests | P0 for all but row 7 | less code, same behavior, proven by replay | row 7 authorized (L4), inline, done (L5); rows 1, 4 and 10's unused candidates authorized (L10), inline, done (L10); rows 2 and 3 authorized (L13, L14), inline, done (L14); row 5 and the statically dead code, inline, done (L17, M6); row 14 replaced and rows 9, 12, 13 measured and kept, inline, done (L18, M7); what is left (6, 8, 9, 11, 12, 13, 15, 16, 17) needs P2 or a decision |
| P2 | Validate: lab checks H1 to H6 on a copy; answer Q1 to Q10 and D1 to D5 | P0 | a design with no open question | host checks done under L17 (L21, M8), inline; Q1 to Q10 and D1 to D5 open: the decisions are the user's |
| P3 | Replace the locate path with the target design in one apply entry point; delete the old path in the same change | P1, P2 | both root causes fixed; replay shows no unintended loss | authorized (L29); split into T1 to T5 below |
| T1 | Domain addressing: snapshot types, analysis text, `addressSuggestions`, tests (S5 domain part, S6) | — | pure functions with a test per rule | delegated (parallel with T4) — done, `604330a` |
| T2 | Read boundary and pipeline: snapshot from Word, handlers, one entry point, deletions (S5, S9, S10) | T1 | the pipeline addresses before it applies | inline — done, `604330a` |
| T3 | Binding and apply per paragraph (S7, S8, S10) | T1 | exact targets, no search outside the paragraph | inline — done, `604330a` |
| T4 | Reasons in the task pane and the diagnostics mapping (S11) | types of T1 | cards say why | delegated (parallel with T1) — done, `604330a` (diagnostics) and `24bae0a` (cards) |
| T5 | Replay in Word against M7's baseline (S12) | T2, T3 | numbers | inline — done, M10: 374/384 and 311/319; `bun run validate` exit 0, `bun run test` 97 files, 770 of 770 |
| P4 | Docs: rewrite `docs/architecture.md` §4 and §7 around the result | P3 | one description of how locating works | not authorized |

## Log

- L1 (2026-12-10): Origin. Beta 1.3.1-beta.5, selection of 3,555 characters, 3 "No encontradas" in `addin-apply-failures.log` (17:27:16Z): e838ba27 (259-character anchor, "No se pudo re-localizar el anchor dentro del wrapper operacional"), 656ac4d0 (context over two paragraphs, tail changed by an earlier suggestion), c58fcb5a (earlier anchor straddles the context end). For both drift failures the diagnostic read reported an unrelated paragraph. See `odd/tasks/comment-layout-latency.md` L38-L39.
- L2 (2026-12-10): User asked for an analysis one level above the bug, then one level above that, then a Judgment Day on the conclusions (S1, S2). Revision 1 written from first-hand reading; Office.js facts checked against the API reference and `node_modules/@types/office-js/index.d.ts` (`uniqueLocalId` `:107017`, `getParagraphByUniqueLocalId` `:102294`, `expandTo` `:108454`, no `DocumentRangeOptions`).
- L3 (2026-12-10): Judgment Day on revision 1: approved, no severe finding, ten gaps confirmed by both judges. While it ran, the user set the method (S4): clean first, measure before removing, one simple validated design, no legacy or fallback branches. Revision 2: two root causes instead of one, an inventory of 17 compensations with the evidence needed for each, the design gaps stated as open questions Q1-Q10, hub hardening demoted to an alternative, and the stages reordered to measure, clean, validate, replace. Revision 2 is not re-judged.
- L4 (2026-12-10): The user answered "Yes" to "¿Empiezo por P0 (medir) junto con el borrado de las pistas de posición?". Authorized: P0 and inventory row 7. Branch `refactor/suggestion-addressing`, on top of the three unpushed commits of `feat/optimistic-resolution`.
- L5 (2026-12-10): Row 7 deleted. Removed `Suggestion.positionHint` and its type, the hint ordering, hint rebase, hint reseed and the Word reread behind them, and the patch fields only they read (`ApplyMutationPatch` is now the paragraph before and after). `LedgerSuggestion` and `toLedgerSuggestion` went with it: the ledger stores the suggestion as it is, and the stored format does not change. Four tests that only exercised hints were deleted and the rest rewritten on plain suggestions; one test added for the rule kept from the old path (a single suggestion does not read the document text). Production input took none of the removed branches, so apply order is unchanged: context position, or reverse order when the text cannot be read. Suite 784/784, `bun run validate` clean. Risk: none.
- L6 (2026-12-10): M1 measured. The hub's `workflows.db` keeps the text sent with each analysis and `stylistic.db` every suggestion, so past analyses can be measured exactly, with no Word and no model call. Result in `## Measurements`: contexts match the sent text exactly in 384 of 384; pure addressing would place 99.0%; 14 of 17 reported failures are batch drift in shapes the rebase refuses; the rebase shape itself applied 30 of 30. Review assessment of b8c23ac: medium, `under_budget`, no review started.
- L7 (2026-12-10): M2 prepared. Lab probe `replay` added in `reject-word-testing` (`src/taskpane/replayProbe.ts`, wired in `taskpane6.ts`, corpus served by a new `GET /lab-corpus` in `webpack.config.js`); the lab compiles with 51 add-in modules bundled. Corpus exported with `--export` to the session scratch folder, next to the copy of the hub databases; both hold real text and are deleted after the run. Not run: it needs a Word process on the user's desktop, which waits for the user's word. Lab changes are uncommitted in the lab repository.
- L8 (2026-12-10): The user allowed Word processes ("Sí, dale, todos los que quieras"). Word was not running, so the lab ran in its own process: dev server with `LAB_DIR` in the session scratch folder, `office-addin-debugging start manifest.xml --no-debug`, autorun `replay` pinned to the sideload file. M2 ran in under two minutes; results in `## Measurements`. `addressingCorpus.mjs --facts` writes the per-suggestion classification (no text) to join with a replay log.
- L9 (2026-12-10): The user answered "Of course" to replaying on one of the old copies in `.ignore/docxs/` to confirm rows 1, 4 and 10 with real formatting. M3 measured (see `## Measurements`). The lab probe gained the mode `replay-in-place` (uncommitted in `reject-word-testing`). The sideload tooling copies a given document as it is, so the scratch copy needs the lab's own `webextension` part written into it before launch; the first try opened the copy with the Stylistic panel it already carried and the probe never ran. Result: 16 of 16 reported failures in reach reproduce, rows 1, 4 and 10's extra candidates did nothing, the scan placed nothing correctly. No formatting change was under any analysed passage, so that case stays untested. Next, not authorized: P1 deletions of rows 1, 4 and the unused candidates of row 10.
- L10 (2026-12-10): To "¿borro ya la búsqueda relajada, el reintento alfanumérico y los dos candidatos sin uso del resolver, con sus tests, repitiendo ambas pruebas antes y después?" the user answered "Ok, que sigue? Porque me voy a ocupar", taken as yes. Deleted: the relaxed search and the first-alphanumeric retry in `WordTextLocatorAdapter` (with `findFirstAlphanumericOffset` and its tests), and the wrapper and paragraph candidates of `ApplySuggestionReplaceRangeResolver` (with its unused `isCurrentOnlyReviewedRange`, the locator dependency and two log methods). Tests: three locator tests rewritten for "exact search, then the scan" (RED first), the two resolver tests replaced by one that expects a failure without a second search (RED first), one navigation test changed from a sync count to the search it issues. `docs/architecture.md` and `docs/TELEMETRY.md` no longer describe the deleted steps. `bun run validate` exit 0; `bun run test` 97 files, 781 of 781. M4: both replays identical before and after. Route: inline. Risk: item 3 (the locator is shared by apply and navigation; navigation was reasoned, not run).
- L11 (2026-12-10): Independent verification of `5426ee7` (read-only, against its parent): no blocker. `locate` is equivalent to the old one except where the relaxed search or the retry returned a range; the replace resolver is equivalent whenever the range Word returned passed, and a failure leaves the same state as the old three-candidate failure. `bun run test` 781 of 781 and `bunx tsc --noEmit` clean, run by the verifier. One leftover fixed here: two sentences of `docs/architecture.md` still named `findFirstAlphanumericOffset`. `docs/word-search-refactor-task-list.md` also names it and stays as it is: it declares itself a historical planning artifact. Two findings for the inventory, not acted on: `navigateToText` with a plain string has no caller in `src` (`ResultsPanelStore` always passes the suggestion), and `SuggestionResolutionObserver` receives a text locator it never uses. Not verified by anyone: navigation in Word.
- L12 (2026-12-10): Native review of `5426ee7` and `a621249` together (assessed high by escalation, item 3; the user chose "Revisar este cambio"; lenses resilience and reliability; lineage `review-b53ef678fcd39242`): approved and acknowledged, no correction opened. Five advisory findings, none blocking, left as later work: (1) and (2), both lenses: if a host returns a replace range that still holds the original side, the apply now fails after the replace was issued, with the tracked change in the document and no annotation, where the old code tried two more ranges first; the evidence that it does not happen (591 replaces) is from one host. (3) If Word rejects the locator the scan derived, `locate` returns nothing, with the same one-host caveat; navigation shares it and was not run. (4) Any counter keyed on the removed "resolver selected" console line would read zero (the lab probe's is the only one known). (5) The resolver test's title says "without searching for another" but asserts only the failure and that the other range got no content control. Open for the user: whether a failed isolation should undo the replace it has already issued; that was already true when all three candidates failed.
- L13 (2026-12-10): The user answered "Claro" to: "El siguiente paso que recomiendo es borrar el escaneo ignorando espacios y el acortado a prefijo. En la copia real no ubicaron nada bien, y su único 'éxito' es el anchor de 3 caracteres marcado con 1. Al quitarlos, ese caso pasaría a ser un fallo visible, y los textos de más de 256 caracteres o que cruzan párrafos seguirían fallando, con otro mensaje. ¿Los borro con el mismo método de antes y después?" The before and after (M5) showed a loss that question did not state: a context that runs into the next paragraph, with its anchor inside one paragraph, applies today through the scan and would stop applying (1 of 384). The question said cross-paragraph texts "seguirían fallando"; that holds for the two whose anchor crosses the break, not for this one. So the full deletion was written, validated and measured, and parked on the local branch `tmp/candidate-full-deletion` (`0604d50`) instead of this branch; the alternative that deletes only row 3 was measured too. The choice between them goes back to the user. The lab probe now records the locator's internal steps only when the locator has them (uncommitted in the lab repository). Route: inline. Risk: item 3 (the locator is shared by apply and navigation; navigation was not run).
- L14 (2026-12-10): Asked "¿Dejo el borrado completo, o solo el del acortado?", after being told that the full deletion loses the context that runs into the next paragraph (1 of 384) and removes the wrong extent reported as success (1 of 384), the user answered: "Sí, bórralos con el mismo método". The full deletion landed as `b53da4a` (the parked commit, unchanged; the temporary branch is deleted). `locate` is one exact, case-sensitive Word search; a text Word does not find or rejects is not found. Deleted with it: `src/core/text-search/` (the scan, the prefix shortening, the quote, diacritic and field-code normalization, their tests), the architecture rail that guarded those primitive names, the container members only the scan read, and the measuring script's model of them. Tests: two rewritten to the new rule (a miss is a miss without reading the container text; a text Word rejects is not found), one added for the behavior kept (any other Word failure is rethrown), one navigation assertion changed from "the body text is read" to "it is not". RED was observed on the old code for the two rewritten tests. `bun run validate` exit 0; `bun run test` 96 files, 770 of 770. Before and after: M5. Known loss until addressing replaces this path: a context that crosses a paragraph break is not found. Now unreachable in the corpus and not touched: row 5. Route: inline. Risk: item 3 (the locator is shared by apply and navigation; navigation was not run).
- L15 (2026-12-10): Independent verification of `b53da4a` (read-only, against `105f756`): no blocker. Every difference in `locate` is "a range before, nothing now", in the shapes M5 names. No caller depends on a located range being shorter than, or spaced differently from, the text searched. `bun run test` 770 of 770, `bunx tsc --noEmit` and `node scripts/checkArchitectureRails.mjs` clean, run by the verifier. Acted on: the rejected-text test made `search()` throw, while Word reports the rejection at `sync()`; it now fails at sync. The import rails still named `domain/text-search` and `core/text-search`; those alternatives are gone. M5 said Word "rejects" the 259-character text; the replay only shows it was not found, and M5 now says so. Left as it is: row 5's code and log lines, unreachable in the corpus. Not verified by anyone: what Word does with a text over its limit beyond "not found", and navigation in Word.
- L16 (2026-12-10): Native review of `105f756..7ae7069` (assessed high by escalation, item 3; the user chose "Revisar este cambio"; lenses resilience and reliability; lineage `review-deeda69b04d44e63`): approved and acknowledged, no correction opened. Advisory findings, none blocking, left as later work: (1) both lenses: a text over Word's limit is now sent to Word, where the old code never sent it. It comes back as not found only if Word fails the sync with an error that names `SearchStringInvalidOrTooLong` (or returns nothing); a host that reports it another way would make `locate` throw. The evidence is one 259-character case on one host, where it was not found and the batch went on. (2) A rejected text and a plain miss both return nothing with no log line, so the two cannot be told apart in diagnostics.
- L17 (2026-12-10): Asked whether to delete row 5 with the same method, the user answered: "Este tipo de preguntas no aportan mucho. Continúa a menos que de que te choques con una decisión que las métricas no puedan resolver". Reading (mine): the cleanup goes on row by row without asking, and a question is due only when something that works would be lost, for a product decision, or outside the cleanup; pushing, publishing and the review's own consent stay with the user. Deleted, in one batch: row 5 (the anchor is searched only inside the located context; on a miss the paragraph is read for the diagnosis, as before); the plain-string form of `navigateToText` with `searchWithFallback` and the `plain-text-not-found` reason; the text locator passed through `ResolveSuggestionCommand` to an observer that never read it; the bare `chunkN-M` tag in the wrapper resolver and the comment-only path; the failure strings nobody produces; the unused exports listed in M6. Tests: one added for the rule kept (the anchor is never searched in the paragraph; RED observed on the old locator), four of the string navigation deleted, one of the legacy tag deleted, one of the unused exports deleted, the failure fixtures rewritten to the messages and `locateFailure` the code really produces. `bun run validate` exit 0; `bun run test` 96 files, 765 of 765. Before and after: M6, no difference. Docs: `docs/architecture.md` no longer says resolution searches text or that the anchor is searched in the paragraph; one bullet removed from `docs/TELEMETRY.md`. Route: inline. Risk: item 3 (the navigation port narrows to a suggestion; the locator is shared with navigation, which was not run in Word).
- L18 (2026-12-10): Continued under L17. Row 9: deleted, measured, restored (M7). The measurement found the one thing it does that nothing else does, so it stays; kept from the attempt: the unreachable `: range` fallback and the constant "mutation target resolved" log line are gone, the test helper lost the mocks of the paragraph search and its unused hooks, and one test now pins the guard (it failed on the code without the search). Row 14: a failed command now says `coveredByExistingContentControl` itself; the orchestrator no longer reads the reason from the message, where any Word error naming a content control was reported as "covered" (test added, RED observed; three expectations of the covered abort now include the field). Rows 12 and 13: counted on the stored analyses (M7), left as they are. `bun run validate` exit 0; `bun run test` 96 files, 767 of 767. Replays of the final state against `3d3caf2`: no difference in outcome, message, locate sequence, resulting text or structure, in either document; undo 15 of 15. Lab: the structure snapshot is a new uncommitted change of `reject-word-testing`. Route: inline. Risk: item 3 (the failure reason is read by the review ledger and the hub diagnostics; its values do not change, only how "covered" is decided).
- L19 (2026-12-10): Independent verification of `06e147a..d79805b` (read-only): no blocker; every behavior difference it found is named in L17, L18, M6 or M7. It walked every place that produces a failed command result: the only reason that changes is the one L18 names (a thrown Word error whose text names a content control is now a command error). `bun run test` 767 of 767, `bunx tsc --noEmit` and `node scripts/checkArchitectureRails.mjs` clean, run by the verifier. Two things it could not settle without Word, left open: a Word match whose text is more than 20 characters shorter than the text searched would have reached the deleted paragraph expansion (no such input is known; none in the corpus); and a document that does hold a bare `chunkN-M` tag now gets a nested wrapper on the track-change path and a new control on the comment-only path, where it was refused or rewrapped before (none in the 27 old copies). Its suggestion of a test for that tag shape was not taken: nothing writes the shape.
- L20 (2026-12-10): Native review of `06e147a..ca67dd6` (assessed high by escalation, item 3; the user chose "Revisar este cambio"; lenses resilience and reliability; lineage `review-68eb5a7f11c7455d`): approved and acknowledged, no correction opened. Advisory findings, none blocking, left as later work: (1) both lenses: the "covered" reason is now set at one return site, for every error the wrapper resolver returns. Today both of its error returns are the covered refusal, and the verifier's walk (L19) found no other producer whose reason changes; the type does not enforce it. (2) Both lenses: a document that holds a bare `chunkN-M` tag is no longer refused, and nothing logs or tests that shape (L19). (3) Both lenses: a partial context match is no longer rescued by the paragraph, and the log lines that told a partial match from a miss went with it; no input is known to reach it, on one host and one corpus, and navigation was not run in Word.
- L21 (2026-12-10): Continued under L17 into the host checks of P2, which only measure (no change to the add-in). H1 to H6 answered on one host (M8). One finding nobody was looking for, H7: a per-range list of tracked changes omits every insertion that has a tracked change before it in the document. Not done: what the resolve path counts or inspects from a list H7 makes incomplete, `acceptAll()` under H7, text boxes, other hosts. What P2 still needs is not measurable: D1 to D5 and the design questions that follow from them.
- L22 (2026-12-10): D2 decided. Asked: "cuando un párrafo tiene cambios pendientes, ¿el análisis debe leer el texto «actual» (como si estuvieran aceptados) o el texto crudo con ambos lados, que es lo que lee hoy? Recomiendo el «actual»". User, verbatim: "Ok". Read as acceptance of the recommendation: the snapshot holds the current reading. Consequence for the design (not yet built): Word's search works on the raw text (M8, H6), so binding a target in a paragraph with pending changes cannot be a plain search of the snapshot text.
- L23 (2026-12-10): D1 decided. User, verbatim: "sí, marquemos como conflicto, pero esto del solapamiento debería reducirse en backend, no es algo solo de nosotros". The add-in applies the first and shows the second as a conflict. The second half is outside this feature: the 10 overlapping suggestions of M1 (2.6%) each overlap another one of the same analysis, and an analysis is one chunk, so they come from one model response. Reducing them belongs to the analysis workflow (backend / hub side). Not raised with that team yet.
- L24 (2026-12-10): D3 asked with the recommendation "no soportarla". User, verbatim: "pero eso significa que perderíamos casos como una corrección de estilo donde se recomienda unir dos párrafos, o mover un fragmento de un parrafo (generalmente inicio) al anterior, o incluso separar dos párrafos (típicamente párrafos largos)". The objection is right about the value and changed the question: measured in M9. Today neither cross-paragraph suggestion works, so nothing working is at stake; Word supports the edits; the add-in's wrapper does not. D3 stays open, now as: support paragraph edits with an artifact that is not a wrapper around the anchor, or report them as unsupported.
- L25 (2026-12-10): D3 decided. Asked: "¿el diseño nuevo debe soportar unir, mover y separar párrafos desde el principio, o los dejamos para una segunda etapa, con un mensaje claro mientras tanto?" (I recommended from the start). User, verbatim: "segunda etapa". This design: a suggestion whose anchor crosses a paragraph break, or whose suggested text holds one, is not applied and says why. Known cost, accepted: the identity of a suggestion stays one control around its anchor, which M9 shows cannot hold these edits, so the second stage will have to revisit I4.
- L26 (2026-12-10): D5 decided. Asked: "si editas un párrafo mientras el análisis está en curso, ¿sus sugerencias quedan invalidadas (con un mensaje «el párrafo cambió, vuelve a analizarlo»), o se intentan aplicar igual si el texto exacto de la sugerencia sigue ahí?", told that invalidating loses something that works today and that the frequency is not measured. User, verbatim: "invalidar entonces". A paragraph whose text differs from its snapshot gets none of its suggestions applied, and the card says the paragraph changed. Answers Q2. Open: D4 (the wording of the cards).
- L27 (2026-12-10): D4 decided. Proposed card texts: changed paragraph "El párrafo cambió. Vuelve a analizarlo."; overlap "En conflicto con otra sugerencia del mismo texto."; repeated anchor "El texto aparece varias veces en el párrafo."; paragraph edits "Los cambios entre párrafos aún no se pueden aplicar."; in the summary they leave "No encontradas" for a group "No aplicadas". User, verbatim: "Sí, me parecen. Pero una pregunta, lo del error que antes elegimos cuando cambia el texto durante el análisis es solo para las secciones que cambiaron, o le hace fallar a todo el texto?". Answer given: only the paragraphs whose text changed (the snapshot and the check are per paragraph, I1 and I3). D1 to D5 are all decided. Still open from the questions: Q1 (an analysis applied in a later Word session, where M8 shows every paragraph key is different).
- L28 (2026-12-10): Q1 answered from the code, not by a decision. I asked the user how to re-find paragraphs "en otra sesión de Word"; user, verbatim: "no te entiendo con otra sesión de word". Checked: the pending analysis and its retry live only in the task pane's memory (`getTaskpaneAsyncAnalysisSessionState`, `src/taskpane/TaskpaneAnalysisHandlers.ts:277-320`); closing Word or the pane loses them. Suggestions are therefore always applied in the session that asked for the analysis, where M8 shows paragraph keys are stable. The snapshot is kept with the pending analysis, same lifetime, and the retry entry point (F14) uses it. The question was withdrawn. Not measured: the keys of other paragraphs after a whole paragraph is inserted or deleted during the analysis.
- L29 (2026-12-10): P3 authorized. I proposed to show the design for approval; user, verbatim: "y qué quieres mostrarme? si sabes que yo no he visto el código, no?". Asked instead: "¿implemento el diseño nuevo en esta rama, validado con el replay, y te aviso cuando haya algo que probar en Word? No subo ni publico nada sin que lo digas." User, verbatim: "Sí, dale". The design is validated by measurement (S12), not by the user reading it; what the user judges is the behavior in Word, on a beta they have not yet authorized. Route: T1 and T4 are independent units with disjoint edit surfaces and run as parallel writers; T2, T3 and T5 inline.
- L30 (2026-12-10): P3 implemented under L29. Changes to the design of S5 to S11 made while building it, each from a measurement or from finding a field with no producer: the snapshot reading per paragraph and `pendingChanges` (M10); the wrapper-holds-the-target rule in place of row 9 (M10); the port is `applySuggestions(targets, snapshot, onProgress)` because binding needs the paragraph texts; the retry keeps the snapshot of the run that left a retryable analysis, in task-pane memory, and fails loudly without one; `observedText` is no longer produced or sent (nothing observes a paragraph text any more: a changed paragraph is reported as such), so `LocateFailureDiagnosis` is its stage only; the class that binds is `ParagraphTargetLocator` (the file-name rail has no "Binder" suffix). `scripts/measure/addressingCorpus.mjs` measured compensations that no longer exist; it now exports the corpus and runs the real `addressSuggestions` over it (375 addressed of 384). Replay results in M10: S12's thresholds are met (374 ≥ 364, 311 ≥ 301), every failure has a reason.
- L31 (2026-12-11): Tests rewritten by two delegated writers (Word adapter; domain and task pane) and docs by a third, disjoint surfaces. The Word-test writer found that `appliedBefore` was recorded in input order while a paragraph is applied last first; fixed so outcomes are recorded in the real apply order, and the test pins it. Final scratch replay on the committed code: 374 / 10 again. Risk: item 3 (the document port, the pipeline composition and the diagnostics body change shape).
- L32 (2026-12-11): Independent verification of `604330a` and `24bae0a` (read-only, with probes on the pure functions): S5 to S11 met, S12 taken from M10; no path applies a suggestion at a wrong place or loses one. Fixed from it: three tests still mocked the removed `getAppliedOriginalTexts`. Left as they are, known: an identical repeated suggestion is now a `conflict` (deduplication never fired in the corpus, M7); a partial selection is analysed and edited by whole paragraphs (S5); an anchor that includes the added tab of an indented paragraph is refused as `unsupported-paragraph-edit`; a target Word's search finds zero times in an unchanged paragraph is reported as `ambiguous`; failed cards with the new reasons stay in the active group and only `not-found` moves to the bottom group.
- L33 (2026-12-11): Native review of `ca67dd6..0df36ed`: assessed high (escalated, item 3), `review_due` true. START refused before any consent prompt with `lens_context_budget_exceeded`: the candidate (98 paths, 9,515 changed lines) is larger than the reviewer's context budget, and no review authority was created. Not reviewed natively; the independent verification of L32 stands. The reviewed boundary stays at `ca67dd6`. Splitting `604330a` into smaller commits that each build is the way to get a native review, and is pending on the user's word.
