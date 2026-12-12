# Not-found suggestion cases (debug backlog)

Real-world suggestions the taskpane marked as **No encontrado**. Each case records
what was observed so it can be reproduced and debugged later. Generic causes live in
[troubleshooting.md](troubleshooting.md#many-suggestions-show-as-no-encontrado).

Status values: `pending` (not investigated), `investigating`, `resolved` (link the fix).

**Capturing new cases:** keep "Enviar al hub las sugerencias que no se pudieron
aplicar" on in the add-in's Settings (the default). Each failed suggestion then lands as one JSON line in
`addin-apply-failures.log` (hub logs folder, included in "Export diagnostics")
with the stored suggestion (anchor, context), the failure `reason` and `stage`, and
the suggestions the batch applied before it (`appliedBefore`). The log no longer
carries the text Word held. Only `not-found` (also sent for `ambiguous` and
`paragraph-changed`), `covered-by-existing-cc` and `command-error` are reported;
`conflict` and `unsupported-paragraph-edit` are not. See
[api-contract.md](api-contract.md#apply-failure-diagnostics).

**How suggestions are placed now** (replaced on 2026-12-10, see
[architecture.md](architecture.md#41-robust-path-apply)): every suggestion is
addressed against a snapshot of the paragraphs read with the analysis text, and
every target of a paragraph is bound to its range before any is changed. A
case below that depends on an earlier change in the same batch moving the text
cannot happen. The case history is kept as it was written.

---

## 2026-11-26 — "audífonos" anchors

**Status:** case A structurally impossible since 2026-12-10: its context is
addressed in the snapshot, so the earlier `fue` → `fueron` change cannot move
it (the 2026-11-26 context rebase that handled it was removed). Case B is still
refused by design, with another reason: its anchor `"audífonos"` overlaps the
anchor of case A (`"y audífonos"`), so the one received later is refused as
`conflict` ("En conflicto con otra sugerencia del mismo texto."), not as
`not-found`. Neither was reproduced on this exact paragraph in a real Word host
after the change.

Real-host check on 2026-11-29 (Word desktop, build of
`fix/same-sentence-context-drift` served by a dev hub): two analysis runs, one
with 40 suggestions over an 8,457-character selection, 0 "No encontradas". Under
observation: those runs do not prove that a same-sentence rebase happened in
them, so a new not-found must be logged here or captured by the hub log.

**Context**

- Host: Word desktop (Windows), track changes on (`Reviewing` mode).
- Document: `Una Típica Historia - Segundo Arco - Segunda Parte.docx`.
- Taskpane header: `Selección activa · 13 caracteres`.
- Result counts: `Todas 22`, `Alta 17`, `Media 3`, `No encontradas 2`.
- Related visible suggestion (found): `fue` → `fueron`, rationale
  "El verbo debe concordar en plural con «el reloj y [los] audífonos»."

**Case A**

- Category: `gramatica`, severity high.
- Anchor not found: `"y audífonos"`
- Message: "Los audífonos son un objeto concreto y conocido en la escena; requieren
  determinación, como «el reloj»."

**Case B**

- Category: `estilo`, kind `comentario`, severity high.
- Anchor not found: `"audífonos"`
- Message: "Antes se presenta «su audífono de traducción» en singular. Conviene
  comprobar si aquí se alude al mismo dispositivo y mantener su número, o aclarar
  que consta de dos piezas."

**Code path when the case was recorded** (replaced on 2026-12-10; this is the
removed flow, kept for the history)

`BatchApplyOrchestrator` applies suggestions end-first, each in its own `Word.run`.
`ApplySuggestionCommand` resolves the range through
`SuggestionTextRangeLocator.locateAnchorInContext`: it first searches the
backend's `context` in the whole `body`, then searches `anchor` only inside that
match (or its paragraph). If the `context` is not found, the result is
`not-found` even when the anchor itself is in the document.

**Prior evidence:** context drift is a known, lab-confirmed cause (H4,
Experiment D in `reject-word-testing/BITACORA_APPLY_SUGGESTION_ISOLATION.md`,
bug `1000-not-found`). Commit `7c00432` then ordered batches by where
each context sits in the document. That ordering does not cover overlapping
contexts: when two suggestions share a sentence, the one whose context starts
later is applied first and can still change text inside the other's context.
Cases A, B and C all fit that residual shape.

**Hypotheses**

1. _Leading:_ shared context mutated by an earlier-applied suggestion. A, B and
   `fue → fueron` sit in the same sentence. End-first order applies `fue → fueron`
   first as a tracked change; if A and B's `context` strings include `fue`, the body
   no longer contains that exact context (it now holds the tracked deletion and
   insertion), so the context search fails. Unverified: Word's behavior for
   `search()` and `Range.text` over tracked deletions still needs host evidence.
2. _Ruled out:_ search limited to the active selection. The locator always
   searches `context.document.body`; the 13-character selection is unrelated.
3. _Open:_ the source text uses a different form (e.g. `audifonos` without accent,
   decomposed `í` (U+0069 U+0301), or a non-breaking space before the word).

**Discriminating evidence:** the console line for A and B's suggestion ids:
`🔬 [ApplySuggestionCommand] "<id>": context not found — ambiguous-location abort`
supports hypothesis 1; a `contextMatchLen=… anchorIndexInMatch=-1` line points
to the anchor or text form instead.

**To reproduce:** open the document, find the paragraph with "el reloj y audífonos",
select the same range, run _Analizar y sugerir_, and capture the analysis telemetry
plus the exact paragraph text (including code points around `audífonos`).

---

## 2026-11-29 — "ella terminaría arrastrada con ella"

**Status:** structurally impossible since 2026-12-10: the anchor is addressed in
the snapshot and bound before the tracked change before it is made, so that
change cannot hide the context (the context rebase that fixed it on 2026-11-29
was removed). Not replayed on this exact paragraph in a real Word host.

**Context**

- Host: Word desktop (Windows), track changes on.
- Same manuscript as the "audífonos" case.
- Taskpane header: `Selección activa · 3454 caracteres`.
- Result counts: `Todas 11`, `Alta 9`, `Media 1`, `No encontradas 1`; status
  "10 aplicada(s), 1 no encontrada(s) (selección)."
- Not reported to the hub: the add-in running in Word did not include the
  apply-failure reporting yet (branch not built or released).

**Case C**

- Category: `estilo`, kind `comentario`, severity high.
- Anchor not found: `"ella terminaría arrastrada con ella"`
- Message: "Los dos pronombres femeninos pueden remitir a Ivana o a Rita y
  obligan a reconstruir quién arrastra a quién. Si Rita es quien acaba
  arrastrada, conviene nombrarla y explicitar que sigue a Ivana."
- Paragraph as Word showed it after the run (tracked changes inline):
  "… Y ~~por supuesto~~ _, por supuesto,_ ella terminaría arrastrada con ella
  como una hoja por la corriente del río." The anchor text itself is intact.

**Reading:** same shape as hypothesis 1 of the "audífonos" case. A tracked
change sits in the same sentence right before the anchor, so a `context` that
spans "por supuesto" no longer matches the body. Unconfirmed: the batch orders
suggestions by context position, so this holds only if the punctuation change
was applied before Case C in the same run, or the context already crossed an
earlier tracked change.
