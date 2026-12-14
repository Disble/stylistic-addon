# Architecture

This document is the authoritative architectural reference for `stylistic-addon`.
It describes the current system, the architectural mismatch that explains the
recent Word text-search bugs, and the approved target architecture for the next
refactor cycle.

This is not a changelog appendix. It is a consolidated, deliberate rewrite of
the project architecture so that implementation, testing, linting, and future
refactors all speak the same language.

Complementary documents:

- [`review-domain-and-track-changes.md`](./review-domain-and-track-changes.md)
  defines the frontend domain and the Track Changes lifecycle policy.
- [`replace-suggestion-identity-proposal.md`](./replace-suggestion-identity-proposal.md)
  records the compound identity correction for replace suggestions.
- [`linting-and-file-anatomy.md`](./linting-and-file-anatomy.md)
  defines the ESLint-driven file anatomy rules for types, styles, constants,
  hooks, helpers, tests, and component folders.
- [`testing.md`](./testing.md)
  defines the canonical testing strategy, confidence tiers, and regression
  workflow.
- [`debugging.md`](./debugging.md)
  defines the evidence-first debugging workflow and investigation ladder.

---

## 1. Frontend domain and architectural intent

The frontend domain of the add-in is:

> **Presentar al usuario sugerencias de estilo provenientes del backend y permitirle aceptarlas, rechazarlas o debatirlas dentro de Word.**

That definition matters because it keeps the project from collapsing into the
wrong abstractions. The add-in is not just a transport shell for a backend, and
it is not just a thin wrapper over Office.js. It owns workflow, consistency,
artifact lifecycle, and user-facing review behavior inside Word.

Several implementation mechanisms are important, but they are not the domain by
themselves:

- `PipelineStateMachine` is workflow state, not domain identity.
- `DocumentReviewState` is an authoritative document-derived snapshot, not the
  whole frontend domain.
- `changeTrackingMode`, content controls, comments, and `Word.search()` are host
  concerns that must remain behind adapters.

The architectural target therefore remains hexagonal, but with sharper internal
boundaries inside the Word adapter side. The recent bugs did not come from the
hexagonal direction being wrong; they came from a capability that grew without a
clear internal module boundary.

---

## 2. Architectural principles

### 2.1 Ports and adapters remain the top-level rule

The dependency rule is strict: outer layers depend on inner layers; inner layers
never depend on outer layers. The presentation layer depends on domain ports and
workflow abstractions. Adapters implement those ports. Infrastructure provides
constants and pure helpers, but never becomes an alternate application layer.

### 2.2 The document is the source of truth

The taskpane is not the source of truth for pending review work. The Word
document is. `DocumentReviewState` is derived from document artifacts, and
`DocumentReviewStateMachine` interprets that snapshot into explicit UI semantics.
This rule remains unchanged.

That same boundary now owns Stylistic's stable `documentUuid`. The add-in
persists document identity in `Office.context.document.settings` through the
document adapter boundary so analysis and feedback stay tied to the actual Word
file instead of user-scoped storage.

The review ledger is a document artifact too: one custom XML part (namespace
`urn:stylistic:review-ledger:v1`) that remembers what Word cannot, namely each
suggestion's content and the outcome history of the author's review. On open it
is reconciled against the operational-wrapper and comment-only content controls
still in the document, and Word wins every disagreement. A ledger that is
unsupported (another schema version) or unreadable is never overwritten.
Settings can remove the ledger (only the ledger: never content controls,
comments, tracked changes or the document UUID), warning first when
suggestions are still pending.

### 2.3 Search is a technical capability, not a business domain module

The project needs a reusable text-location capability, but it should not be
mis-modeled as pure editorial domain logic. The correct split is:

- a **host adapter** that asks Word for the text through Office.js,
- consuming workflows and commands that depend on the capability instead of
  reimplementing search details.

This distinction is essential. If Office.js details leak into the core, the
boundary becomes fake. If the core remains pure, it becomes reusable and
testable.

### 2.4 Resolution is a workflow, not a giant command body

`ResolveSuggestionCommand` may remain the entry point for accept/reject, but it
must stop owning location, observation, cleanup, and result mapping in one file.
The command should orchestrate collaborators. The collaborators should own the
real responsibilities.

### 2.5 The hub token is a host boundary

There are no user accounts. Stylistic Hub serves the task pane and injects its
API token as `<meta name="stylistic-hub-token">`. The composition root reads it
once with `readHubToken()` and builds one `HttpClient` against the task pane's
own origin plus `/api/v1` (`src/infrastructure/hub/`). Every hub adapter
(analysis, feedback, preferences) shares that client and sends the token as a
bearer token. Without the token, analysis refuses to start and tells the user to
open the pane from the hub; there is no fallback backend. Do not persist the
token anywhere: not in `OfficeRuntime.storage`, document settings, custom XML
parts or Content Controls.

### 2.6 Taskpane shell — main vs settings views

The taskpane shell is a state-driven view switcher, not a single page. Three
surfaces are mutually exclusive at the App level:

- **`view === "main"`** → analysis workflow (analyze CTA,
  selection preview, progress, results, cleanup CTAs, status bar) plus a
  persistent bottom `SettingsToolbar` exposing the gear icon. The workflow
  itself has three presentational modes derived from runtime state
  (`resolveAppSurfaces`): an **analysis** mode (`AnalysisProgressHero`, the one
  full waiting screen, shown for every analysis whether or not cards were on
  screen; the earlier cards come back when it ends without results); an **idle
  hero** mode (`HeroEmptyState` wrapping the analyze CTA and selection chip
  around a brand illustration) when no analysis is running, no progress is
  visible, and no results have been rendered; and an **active** mode (flat
  `AnalyzeSection` → `SelectionPreview` → `ResultsPanel`
  layout) while there are results on screen. The branch is owned by the `App` shell via an `isIdle` selector
  composed from `TaskpaneShellStore` and `ResultsPanelStore`. While the pane
  opens, an idle workflow shows `ReviewRestoringSkeleton` instead of the hero
  until the bootstrap has read the review saved in the document
  (`isRestoringReview`, cleared after the restored cards are in place or the
  read fails). Without it the hero flashes before the restored cards replace it.

  The waiting screen is driven by pipeline events, not by a parallel path.
  `createAnalysisWaitingObserver` subscribes to the same emitter as the
  progress observer and feeds `TaskpaneShellStore.waiting`
  (`AnalysisWaitingState`: stage, last hub view, per-section start stamps,
  the document name, the suggestion being marked). `deriveWaitingView(state, nowMs)` is a
  pure view model: the six-node journey (Texto, Revisión, Instrucciones,
  Corrección, Ubicación, Marcado; only the active node shows its label, and
  `NODE_BY_PASS` maps each hub pass to its node), the Leyendo/Anotando/Repasando
  pills (none during the quick checks), the editor-voice
  lines, the quill, and the marking card with its real tally. The screen
  stacks from the top: a header row (title and document name, with no elapsed time), the
  quill, the journey, the headline and the pills, with the actions pinned at
  the bottom. The category
  pills and "+1" notices of the correction pass are illustration driven by a
  local clock, never data. When the analysis ends the pane goes straight to
  the results, where `ResultsSummaryStrip` states how many changes were marked
  and folds away after about five seconds.
- **`view === "settings"`** → `SettingsView` page (back arrow, "Settings"
  title, the analysis-profile preference selector, the correction
  instructions and the apply-failure reporting and Word comments switches,
  plus an immediate, confirmed action that clears the review
  memory outside the draft-and-save form). Designed to host additional setting
  groups (display language, defaults, etc.) over time without touching the
  shell.

Active view is owned by `TaskpaneViewStore` (Zustand) with a single field
`view: "main" | "settings"`. Toggling is mediated by `setTaskpaneView`.

Components must follow the strict
folder anatomy required by `checkReactComponentRails.mjs` and dharness (`index.ts`,
`Component.tsx`, `Component.types.ts`, optional `Component.hooks.ts`, sibling
`__tests__/`).

The analysis profile is also a **settings-owned user preference**, not a
per-run workflow input controlled from the main screen. The canonical profile
list lives in `src/infrastructure/config/config.constants.ts` as `DEFAULT_PROFILES`; UI options
must be derived from that single source of truth instead of duplicating labels
in taskpane-local constants. The persisted selection is restored from
`OfficeRuntime.storage` through `OfficeUserPreferencesAdapter` during
`bootstrapTaskpane()`, validated against the supported `AnalysisProfileId`
whitelist, then mirrored into `TaskpaneShellStore.selectedGenero`.
While an analysis run is active, the selector in `SettingsView` must stay
disabled so the persisted preference cannot diverge from the pipeline snapshot
already in flight.

---

## 3. Current system overview

The current architecture already has several strong decisions in place:

- analysis is modeled as a Chain of Responsibility pipeline,
- Word document operations are hidden behind `IDocumentPort`,
- every suggestion is addressed against an in-memory `DocumentSnapshot` by a
  pure domain function before Word is touched, and the Word adapter binds each
  address to an exact range instead of searching for it (section 4.1),
- Track Changes lifecycle is owned by `BatchApplyOrchestrator`, not by each
  apply command,
- apply-time operational wrapper creation never disables Track Changes; wrappers
  are identity/scope artifacts, not lifecycle toggles,
- native Track Changes suggestions use operational-wrapper identity metadata to
  avoid false terminal certainty from weak observation,
- replace, delete-only, and formatting suggestions are explicit Word adapter
  subtypes because Word exposes different evidence for each one,
- ambiguous resolution states degrade to `unobservable` or `identity-lost`
  instead of pretending certainty.

The main problem is not the overall direction. The problem is the uneven maturity
of the search and resolution sub-architecture inside the Word side of the
system.

### 3.1 Current component diagram

Presentation is React-owned under `src/taskpane/**`. `taskpane.ts` remains the
Office/host composition root; `main.tsx` bootstraps React with Fluent UI v9
providers; taskpane UI state is React-facing and should use Zustand stores rather
than hand-rolled listener registries.

```mermaid
flowchart LR
  subgraph PRESENTATION["Presentation"]
    TP["taskpane.ts\nOffice composition root"]
    IDX["main.tsx\nReact + FluentProvider bootstrap"]
    APP["React taskpane components"]
    ZS["Zustand taskpane stores"]
  end

  subgraph DOMAIN["Domain / Application"]
    PORTS["ports.types.ts\nIDocumentPort / IAnalysisPort / IFeedbackPort"]
    PIPE["PipelineOrchestrator"]
    HANDLERS["Read / Check / Chunk / Analyze / Apply Handlers"]
    ADDR["applyAnalysisSuggestions\naddressSuggestions (pure)"]
    MED["ReviewSessionMediator"]
    WF["SuggestionResolutionWorkflow"]
    SM["DocumentReviewStateMachine"]
  end

  subgraph WORD["Adapters / Word"]
    WA["WordAdapter\nFacade"]
    BAO["BatchApplyOrchestrator"]
    ASC["ApplySuggestionCommand"]
    RSC["ResolveSuggestionCommand\nCurrent hotspot"]
    PTL["ParagraphTargetLocator\nbinds addresses to ranges"]
    WTLA["WordTextLocatorAdapter\nnavigation fallback search"]
    CLEAN["CommentCleanup"]
  end

  subgraph BACKEND["Adapters / Stylistic Hub"]
    MA["HubAnalysisAdapter"]
    MCF["HttpClient\nHub token bearer header"]
    RETRY["RetryAnalysisDecorator"]
    FB["HubFeedbackAdapter"]
    LFD["HubApplyFailureDiagnosticsAdapter"]
    PREF["HubUserCorrectionPreferencesAdapter"]
  end

  subgraph HOST["Word Host Artifacts"]
    DOC["Word Document"]
    CCC["Content Controls"]
    TC["Tracked Changes"]
    COM["Comments"]
  end

  TP --> IDX
  IDX --> APP
  APP --> ZS
  TP --> PIPE
  TP --> PREF
  PIPE --> HANDLERS
  HANDLERS --> PORTS
  HANDLERS --> ADDR
  ADDR --> WA
  HANDLERS --> RETRY
  RETRY --> MA
  MA --> MCF
  FB --> MCF
  PREF --> MCF

  TP --> MED
  APP --> MED
  MED --> WF
  MED --> SM
  WF --> WA
  WF --> FB

  WA --> BAO
  BAO --> PTL
  BAO --> ASC
  WA --> RSC
  WA --> WTLA
  WA --> CLEAN

  ASC --> DOC
  RSC --> DOC
  CLEAN --> DOC
  DOC --> CCC
  DOC --> TC
  DOC --> COM

```

### 3.2 Current file map

Modules split into role files live in their own folder, `<dir>/<Module>/<Module>.ts`
(see [`linting-and-file-anatomy.md`](./linting-and-file-anatomy.md)). The tree
below lists modules by name; each folder also holds its role files
(`.types.ts`, `.constants.ts`, `.helpers.ts`), an `index.ts` barrel and `__tests__/`.
A few small single-file modules still sit directly in their area folder.

```text
src/
├── domain/
│   ├── ports/
│   │   └── ports.types.ts
│   ├── addressing/
│   │   ├── addressSuggestions/
│   │   ├── buildAnalysisText.ts
│   │   └── applyAnalysisSuggestions.ts
│   ├── analysis/
│   │   ├── AnalysisPoller/
│   │   └── AnalysisRequestError.ts
│   ├── chunking/
│   │   └── chunker/
│   ├── diagnostics/
│   │   ├── PreferenceGatedApplyFailureDiagnostics.ts
│   │   └── reportApplyFailures/
│   ├── pipeline/
│   │   ├── PipelineContext/
│   │   ├── PipelineStateMachine/
│   │   ├── PipelineEvents/
│   │   ├── PipelineOrchestrator.ts
│   │   └── handlers/
│   │       ├── ReadTextHandler/
│   │       ├── CheckConnectionHandler.ts
│   │       ├── ChunkTextHandler.ts
│   │       ├── AnalyzeChunksHandler.ts
│   │       └── ApplySuggestionsHandler.ts
│   ├── review/
│   │   ├── DocumentReviewStateMachine/
│   │   ├── ReviewLedger/
│   │   ├── ReviewLedgerRecordingResolver/
│   │   ├── ReviewLedgerRepository/
│   │   └── ReviewSessionMediator/
│   ├── stateMachine/
│   │   └── TransitionStateMachine/
│   ├── suggestion/
│   │   ├── SuggestionStateMachine/
│   │   └── SuggestionResolutionWorkflow/
│   └── user-preferences/
├── adapters/
│   ├── word/
│   │   ├── WordAdapter.ts
│   │   ├── WordTextSourceAdapter/
│   │   ├── BatchApplyOrchestrator/
│   │   ├── ApplySuggestionCommand/
│   │   ├── ReplaceIdentityParser/
│   │   ├── StylisticCommentBuilder/
│   │   ├── WordTextLocatorAdapter/
│   │   ├── WordTextLocatorContext/
│   │   ├── apply-comments/
│   │   ├── apply-suggestion/
│   │   ├── cleanup/
│   │   │   └── CommentCleanup/
│   │   ├── ledger/
│   │   ├── location/
│   │   │   ├── ParagraphTargetLocator/
│   │   │   ├── SuggestionArtifactLocator/
│   │   │   └── SuggestionTextRangeLocator.ts
│   │   └── resolve-suggestion/
│   │       ├── ResolveSuggestionCommand.ts
│   │       ├── SuggestionLocator.ts
│   │       ├── SuggestionResolutionObserver/
│   │       ├── SuggestionResolutionCleanup/
│   │       ├── DocumentReviewStateInspector.ts
│   │       ├── CommentOnlySuggestionResolver.ts
│   │       ├── ResolveSuggestionTrackChangeOrchestrator.ts
│   │       ├── ResolveSuggestionCommentOnlyOrchestrator.ts
│   │       ├── ResolveSuggestionOperationalExecutor.ts
│   │       ├── ResolveSuggestionOutcomeBuilder/
│   │       └── ResolveSuggestionResultFactory.ts
│   ├── hub/
│   │   ├── HubAnalysisAdapter/
│   │   ├── HubFeedbackAdapter.ts
│   │   ├── HubApplyFailureDiagnosticsAdapter/
│   │   └── HubUserCorrectionPreferencesAdapter/
│   ├── observability/
│   ├── preferences/
│   └── RetryAnalysisDecorator.ts
├── infrastructure/
│   ├── config/
│   │   └── config.constants.ts
│   ├── errors/
│   ├── http/
│   │   └── HttpClient/
│   └── hub/
│       └── HubConnection.helpers.ts
└── taskpane/
    ├── main.tsx
    ├── taskpane/
    │   └── taskpane.ts
    ├── TaskpaneBootstrap/
    ├── TaskpaneShellStore/
    ├── TaskpaneViewStore/
    ├── ResultsPanelStore/
    ├── SelectionPreviewStore/
    ├── components/
    ├── taskpane.html
    └── taskpane.css
```

`TransitionStateMachine` is the shared table-driven state machine behind
`PipelineStateMachine`, `DocumentReviewStateMachine` and `SuggestionStateMachine`.
The chunker lives in the domain (`src/domain/chunking/chunker/`) and the
configuration constants in `src/infrastructure/config/config.constants.ts`.
`AnalyzeChunksHandler` takes a required `pollIntervalMs` that the composition
root (`src/taskpane/taskpane/`) supplies from that configuration, so
the domain never imports infrastructure.

### 3.3 Real boundary rule for the Word host

The real boundary today is:

> The `Word` global may only appear inside `src/adapters/word/**`.

That is the actual implemented rule and the actual linter scope. It is more
accurate than the older wording that implied only `WordAdapter.ts` touched the
Word host. In reality, `ApplySuggestionCommand.ts`, `ResolveSuggestionCommand.ts`
and `BatchApplyOrchestrator.ts` also use `Word` directly, which is acceptable as
long as the dependency stays inside the Word adapter boundary.

---

## 4. Why some features were robust and others were fragile

The recent bug pattern was not “Word search is bad” in the abstract. The real
issue was unsafe localization boundaries:

- **apply** needs a precise text range before it mutates,
- **navigate** must never select a plausible-but-wrong occurrence,
- **resolve** must fail closed before accept/reject mutations,
- shared lookup logic must be reused without coupling the workflows together.

### 4.1 Robust path: apply

Apply never searches the document for a context or an anchor. It places each
suggestion in three steps (replaced on 2026-12-10, see
`odd/tasks/suggestion-addressing.md`):

1. **Snapshot.** `ReadTextHandler` calls `IDocumentPort.getTextToAnalyze()`,
   which returns the analysis text and a `DocumentSnapshot`: the paragraphs in
   scope (the selection's, else the body's), each with `key` (Word
   `uniqueLocalId`), `text`, `indented` and `pendingChanges`. A paragraph with
   pending tracked changes is read as the reviewed ("Current") text; the others
   as `paragraph.text`. The analysis text is built from the snapshot
   (`buildAnalysisText`). The snapshot lives in memory only, with the pipeline
   context and, for the retry query, with the pending analysis
   (`retryableSnapshot` in `TaskpaneAnalysisHandlers.ts`).
2. **Addressing (pure).** `addressSuggestions(snapshot, suggestions)` finds each
   suggestion's `context` in the analysis text, then its `anchor` inside that
   context (each matched exactly, else ignoring whitespace), and returns an `address` (paragraph key, offset, length) and the
   `targetText` it covers. It refuses a suggestion with one of these reasons:
   - `command-error`: empty anchor (insert-only suggestions are not supported),
   - `not-found`: the context or the anchor is not in the text,
   - `ambiguous`: the context or the anchor matches more than once,
   - `unsupported-paragraph-edit`: the span is not inside one paragraph, or a
     track-change `suggestedText` holds a line break,
   - `conflict`: the span intersects one addressed before it.

   `applyAnalysisSuggestions` is the single entry point for the pipeline and the
   retry query: it addresses, calls `IDocumentPort.applySuggestions`, and
   returns both failure lists merged.

3. **Binding and apply.** `BatchApplyOrchestrator` runs one `Word.run` per
   paragraph. `ParagraphTargetLocator` first binds every target of the
   paragraph, then `ApplySuggestionCommand.applyAt(context, range)` applies them
   last first, so no change moves a range that is still unapplied. Binding:
   - the paragraph is fetched by key; if it is gone or its text differs from
     the snapshot, every target of the paragraph fails with
     `paragraph-changed`,
   - a target is the n-th hit of a case-sensitive `paragraph.search`, n being
     its place among the occurrences of the text in the snapshot; hits that read
     empty inside deleted text are dropped, and if Word finds a different count
     the target fails with `ambiguous`,
   - a target longer than 255 characters is bound as head and tail searches
     joined with `expandTo`, and the joined text must equal the target,
   - a text Word rejects as invalid or too long is a `command-error`.

Because every target is bound before any is changed, an earlier suggestion
cannot move the text a later one needs, and paragraphs do not depend on each
other. There is no context ordering and no rebase of contexts after a change.
The command locates nothing: the operational wrapper it creates or reuses must
hold exactly the target text, otherwise a wrapper this apply created is removed
and the suggestion fails.

Failures reach the hub's diagnostics only for `not-found` (also sent for
`ambiguous` and `paragraph-changed`), `covered-by-existing-cc` and
`command-error`; `conflict` and `unsupported-paragraph-edit` are not reported.
Every failure lists the ids the batch applied before it (`appliedBefore`)
([api-contract.md](api-contract.md#apply-failure-diagnostics)).

For native Track Changes suggestions, apply creates or reuses an operational
wrapper Content Control before the Word mutation. That wrapper defines the
mutation scope and persists identity metadata, but it does **not** own Track
Changes state. The batch apply workflow must already have enabled Track Changes
when needed, and wrapper creation must not temporarily set `changeTrackingMode`
to `off`.

The Word adapter currently distinguishes three supported native subtypes:

- **replace** — performs `insertText(suggestedText, replace)` and annotates the
  isolated current/inserted side,
- **delete-only** — treats `suggestedText: ""` as a deletion, performs
  `insertText("", replace)`, and annotates the operational wrapper/delete side
  because Word can expose an empty mutation range,
- **formatting** — treats exact markdown `*anchor*` / `**anchor**` as transport
  encoding for italic/bold and mutates `range.font` instead of inserting literal
  asterisks.

This rule is deliberately strict. Real Word validation showed that wrapper
creation succeeds while Track Changes is active, and disabling Track Changes
around wrapper creation can leave later replacements visible but untracked when
Word invalidates the path. Do not reintroduce that behavior as a defensive
fallback.

### 4.2 Robust path: navigation

`WordAdapter.navigateToText()` first tries to relocate the real Word artifact
through persisted identity:

- `track-change` suggestions use the operational wrapper tag
  `stylistic-operational-wrapper:{id}` plus subtype-aware operational-wrapper
  title metadata,
- `comment-only` suggestions use the canonical tag
  `stylistic:comment-only:{id}`.

Only when the artifact is absent does navigation fall back to text. That fallback
is deliberately strict: locate `context` first, then locate `anchor` inside that
localized scope. Navigation must **never** search `anchor` globally when
`context` is missing, because selecting a table-of-contents or heading occurrence
is worse than refusing to navigate.

If artifact lookup is ambiguous, metadata is corrupt, the context cannot be
localized, or Word throws, the adapter returns a semantic navigation result and
the taskpane informs the user instead of silently pretending navigation worked.

### 4.3 Historically fragile path: resolution

`ResolveSuggestionCommand` used to do too much and used a weaker local search
fallback. It mixed:

- content control selection,
- candidate ranking,
- identity validation,
- tracked change observation,
- comment lookup,
- comment cleanup,
- anchor cleanup,
- post-resolution state inspection,
- final result shaping.

That asymmetry is now removed. Resolution does not search text at all: it finds
its target through the persisted artifact identity.

### 4.4 Diagnostic diagram: shared localization boundaries

```mermaid
flowchart TB
  subgraph APPLY["Apply path"]
    A0["addressSuggestions\n(pure, snapshot)"] --> A1["BatchApplyOrchestrator"]
    A1 --> A2["ParagraphTargetLocator"]
    A2 --> A3["paragraph by key + n-th exact hit"]
    A1 --> A4["ApplySuggestionCommand.applyAt"]
  end

  subgraph NAV["Navigation path"]
    N1["WordAdapter.navigateToText"] --> N2["SuggestionArtifactLocator"]
    N2 --> N3["select safe artifact range"]
    N2 --> N4["missing artifact only"]
    N4 --> N5["SuggestionTextRangeLocator"]
    N5 --> N6["context -> anchor"]
    N5 --> N8["WordTextLocatorAdapter"]
    N2 --> N7["ambiguous / identity-lost => no navigation"]
  end

  subgraph RESOLVE["Resolution path"]
    R1["ResolveSuggestionCommand"] --> R2["SuggestionArtifactLocator"]
    R2 --> R3["SuggestionResolutionObserver"]
    R3 --> R4["tracked-change evidence"]
    R1 --> R5["accept/reject executor"]
  end
```

The key rule is: reuse localization services, not complete workflows. Apply binds
addresses taken from the snapshot and shares no search with the other two;
navigation and resolution share the artifact locator, and only navigation's
fallback searches text. Navigation selects only; apply inserts text; resolution
accepts/rejects tracked changes.

---

## 5. Current data flows

### 5.1 Analysis pipeline flow

```mermaid
flowchart TD
  U["User clicks Analizar y sugerir"] --> T["taskpane.ts"]
  T --> P["PipelineOrchestrator"]
  P --> H1["ReadTextHandler"]
  H1 --> H2["CheckConnectionHandler"]
  H2 --> H3["ChunkTextHandler"]
  H3 --> H4["AnalyzeChunksHandler"]
  H4 --> H5["ApplySuggestionsHandler"]
  H5 --> AD["applyAnalysisSuggestions\naddressSuggestions on the snapshot"]
  AD --> WA["WordAdapter.applySuggestions"]
  WA --> BAO["BatchApplyOrchestrator"]
  BAO --> ASC["ApplySuggestionCommand"]
```

This flow is already well aligned with the project architecture. Each phase owns
one concern, partial success is intentional, and the apply boundary is explicit.
`ReadTextHandler` keeps the `DocumentSnapshot` in the pipeline context, and the
apply phase addresses against it; nothing else reads the document between the
read and the apply.

### 5.2 Resolution flow

```mermaid
flowchart TD
  U["User clicks Accept / Reject"] --> SCR["SuggestionCardRenderer"]
  SCR --> MED["ReviewSessionMediator"]
  MED --> WF["SuggestionResolutionWorkflow"]
  WF --> WA["WordAdapter.acceptSuggestion / rejectSuggestion"]
  WA --> RSC["ResolveSuggestionCommand"]
  RSC --> DOC["Word artifacts + tracked changes + comments"]
  WF --> FB["FeedbackAdapter (non-blocking)"]
  MED --> SM["DocumentReviewStateMachine"]
```

This flow is conceptually correct at the outer layers. The weak spot is the
internal decomposition of `ResolveSuggestionCommand`, not the mediator/workflow
relationship.

**Optimistic card, certified result.** `ResultsPanelStore` moves the clicked
card to the processed group at once, in a "Confirmando en Word…" state, and
queues the mediator call. The queue runs the calls one at a time, in click
order. The card's final state, the summary counts, the CTAs and the feedback
change only when the mediator returns a certified result. If Word does not
confirm, the card goes back to where it was, with its actions and a note: before
the nearest card that followed it at click time and is still in that group. A
queued click whose results panel was replaced before its turn (a new analysis
or a restore) skips its Word call, because the card it targeted no longer
exists.

The queue itself lives in `ResolutionQueueStore`. It has no timeout that
releases the next job: an Office.js batch is not transactional and may still
finish in Word, so starting the next job early would break click order. A job
that runs longer than `WORD_SLOW_NOTICE_MS` (10 s) shows "Word sigue
trabajando…" in the results panel and logs a warning; the notice clears when
the job ends. Actions that also touch Word (analysis, retry, comment cleanup, disabling Track
Changes, clearing the review memory) first await
`whenResultsPanelResolutionsIdle()`.

**Comment last.** Inside the resolve `Word.run`, the Stylistic comment delete
is the last host operation, with no read after it. The cleanup preview is
computed earlier in the same run. Word lays out comments in the background,
and a host read issued before that layout finishes waits for it (about 2.5 s on
large documents in Print Layout). The apply phase does not insert comments at
all: `BatchApplyOrchestrator` returns them as `pendingComments`, and the task
pane shows the results and writes the review memory first. Only then does it
queue `IDocumentPort.insertPendingComments` as the first job of the resolution
queue, so a click on a card waits for the comments instead of racing them. If
apply ran but the analysis fails before the results are shown, the analysis
handler still queues those comments, so applied suggestions do not lose them.
The per-user setting "Insertar comentarios en Word" (on by default, stored by
`IUserPreferencesPort.getWordComments`) turns this insertion off: nothing is
queued, while the cards, the review memory and the content controls stay the
same. Nothing locates or reconciles suggestions through comments, and
resolution already tolerates a missing comment, so Accept and Reject still
delete a comment left by an earlier analysis and skip the delete when there is
none.

### 5.3 Document review state flow

```mermaid
flowchart TD
  DOC["Word document"] --> SNAP["DocumentReviewState snapshot"]
  SNAP --> DSM["DocumentReviewStateMachine"]
  SNAP --> MED["ReviewSessionMediator"]
  DSM --> TP["taskpane.ts rendering decisions"]
  MED --> TP
```

This remains the correct source-of-truth model. No future refactor should move
pending-state authority into taskpane-local state.

---

## 6. Design patterns in the current system

The project already uses several patterns well. The upcoming refactor should
strengthen them instead of replacing them with ad-hoc glue.

| Pattern                      | Location                                                   | Why it matters                                                                                              |
| ---------------------------- | ---------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------- |
| Chain of Responsibility      | `domain/pipeline/handlers/`                                | Keeps analysis phases isolated and composable.                                                              |
| Mediator                     | `domain/review/ReviewSessionMediator.ts`                   | Prevents taskpane logic from becoming workflow glue.                                                        |
| State                        | `PipelineStateMachine.ts`, `DocumentReviewStateMachine.ts` | Makes workflow and review UI semantics explicit.                                                            |
| Command                      | `ApplySuggestionCommand.ts`, `ResolveSuggestionCommand.ts` | Gives explicit mutation entry points for apply and resolve.                                                 |
| Facade                       | `WordAdapter.ts`                                           | Preserves the `IDocumentPort` boundary for the rest of the app.                                             |
| Decorator                    | `RetryAnalysisDecorator.ts`                                | Keeps retry behavior outside the backend transport adapter.                                                 |
| Operational Wrapper Identity | `ApplySuggestionCommand.ts` + identity parser docs         | Corrects the false assumption that one inserted-side content control equals every Track Changes suggestion. |
| Partial Success              | pipeline and Word operations                               | Maximizes user value even when some chunks or suggestions fail.                                             |

The refactor approved for the next cycle introduces additional intentional
pattern usage:

- **Orchestrator + collaborators** for resolution,
- **Result factory** for consistent `SuggestionActionResult` shaping,
- **Dedicated locator and observer services** inside the Word adapter boundary.

---

## 7. Target architecture for text search and resolution

The next architectural step is to treat text location as a first-class technical
capability with a clear internal boundary. The goal is not to move Word behavior
into the domain. The goal is to separate pure matching logic from Office.js
execution and then make all consumers depend on the same capability.

### 7.1 Target component diagram

```mermaid
flowchart LR
  subgraph PRESENTATION["Presentation / Workflow"]
    SCR["SuggestionCardRenderer"]
    MED["ReviewSessionMediator"]
    WF["SuggestionResolutionWorkflow"]
  end

  subgraph PORTS["Port boundary"]
    IDOC["IDocumentPort"]
  end

  subgraph WORD["Adapters / Word target"]
    WA["WordAdapter"]
    RSC["ResolveSuggestionCommand\nThin orchestrator"]
    LOC["SuggestionLocator"]
    OBS["SuggestionResolutionObserver"]
    EXEC["TrackedChangeResolutionExecutor"]
    CLEAN["SuggestionResolutionCleanup"]
    STATE["DocumentReviewStateInspector"]
    TPORT["ITextLocatorPort"]
    WTLA["WordTextLocatorAdapter"]
    IDP["ReplaceIdentityParser"]
    RESULT["ResolveSuggestionResultFactory"]
  end

  subgraph HOST["Word Host"]
    DOC["Word document"]
    CCC["Content Controls"]
    TC["Tracked Changes"]
    COM["Comments"]
  end

  SCR --> MED
  MED --> WF
  WF --> IDOC
  IDOC --> WA
  WA --> RSC

  RSC --> LOC
  RSC --> OBS
  RSC --> EXEC
  RSC --> CLEAN
  RSC --> STATE
  RSC --> RESULT

  LOC --> IDP
  OBS --> IDP
  WTLA --> TPORT

  OBS --> CCC
  OBS --> TC
  OBS --> COM
  CLEAN --> CCC
  CLEAN --> COM
  STATE --> DOC
```

### 7.2 Target file diagram

```text
src/
├── domain/
│   └── ports/
│       └── ports.types.ts
├── adapters/
│   └── word/
│       ├── WordAdapter.ts
│       ├── ApplySuggestionCommand/
│       ├── WordTextLocatorAdapter/
│       ├── BatchApplyOrchestrator/
│       ├── ReplaceIdentityParser/
│       ├── location/
│       │   └── ParagraphTargetLocator/
│       └── resolve-suggestion/
│           ├── ResolveSuggestionCommand.ts
│           ├── SuggestionLocator.ts
│           ├── SuggestionResolutionObserver/
│           ├── SuggestionResolutionCleanup/
│           ├── DocumentReviewStateInspector.ts
│           ├── CommentOnlySuggestionResolver.ts
│           └── ResolveSuggestionResultFactory.ts
└── taskpane/
    └── taskpane/
        └── taskpane.ts
```

### 7.3 Target responsibility split

#### `WordTextLocatorAdapter`

Owns Office.js execution details:

- `container.search(...)`,
- `context.sync()`,
- `SearchStringInvalidOrTooLong` handling,
- Word-specific search options.

This module is the only place that should know how Word executes search.

Current implementation status:

- `WordTextLocatorAdapter.ts` owns the location strategy: one exact Word
  search.
- Apply does not use it. `ApplySuggestionCommand.ts` locates nothing; the batch
  binds ranges through `location/ParagraphTargetLocator.ts`, which runs its own
  exact, case-sensitive `paragraph.search` inside one paragraph.
- `WordAdapter.ts` routes navigation fallback search through the locator,
  leaving only higher-level fallback orchestration in the adapter.
- `ResolveSuggestionCommand.ts` does not use the locator: resolution works from
  the persisted artifact identity. Apply and navigation share the one
  Word-facing search path.
- `WordTextLocatorContext.ts` is still a real boundary file, not a barrel: it
  owns the shared types plus the currently authorized default-locator wiring.

#### `SuggestionTextRangeLocator`

Owns suggestion-level textual localization:

- find the backend-provided `context` in the Word body,
- find `anchor` only inside the localized context,
- return `null` instead of widening to the paragraph or to a global body-wide
  anchor search.

This locator is read-only and is used only by navigation, as a fallback
selection target when no persisted artifact exists. It diagnoses nothing and
rebases nothing. Apply does not use it: its ranges come from
`ParagraphTargetLocator` (section 4.1).

#### `ParagraphTargetLocator`

Owns the binding of an address to a Word range (`location/`):

- fetch the paragraph by its snapshot key and compare its text with the
  snapshot (`paragraph-changed` on a mismatch or a missing key),
- bind each target as the n-th exact hit of a search inside that paragraph,
  checking that Word finds as many occurrences as the snapshot holds
  (`ambiguous` otherwise),
- bind targets over 255 characters as a head and a tail joined with
  `expandTo`,
- change nothing in the document, so every target of the paragraph is bound
  before any is applied.

#### `SuggestionArtifactLocator`

Owns persisted Stylistic artifact lookup:

- track-change suggestions: exact operational wrapper tag
  `stylistic-operational-wrapper:{id}` plus valid operational-wrapper metadata
  for the expected subtype,
- comment-only suggestions: exact canonical tag `stylistic:comment-only:{id}`,
- load every proxy-backed identity field that downstream resolution steps will
  read later (`tag`, `title`, and similar properties),
- duplicate valid wrappers become `ambiguous-location`,
- malformed Stylistic metadata becomes `identity-lost`,
- no selected artifact is returned unless the lookup is unique and safe.

This locator is shared by navigation and accept/reject resolution. Navigation
selects the safe artifact range. Resolution continues with tracked-change
observation and mutation after the artifact is located.

Office.js reminder: locating a Content Control does not materialize all of its
properties automatically. If later workflow phases read `selectedCc.tag` or
`selectedCc.title`, the locator contract must ensure those fields were loaded
before returning. Real Word will throw on unloaded proxy reads even if tests use
permissive plain-object mocks.

#### `SuggestionLocator`

Owns resolution-specific artifact orchestration:

- delegate base artifact lookup to `SuggestionArtifactLocator`,
- find colocated stylistic comments when required,
- return one located artifact bundle to the resolution workflow.

Current Phase 4 status:

- `SuggestionLocator.ts` now delegates content-control lookup and candidate
  classification to `SuggestionArtifactLocator`; it keeps colocated comment
  discovery because that is resolution-specific.
- `ResolveSuggestionCommand.ts` no longer performs tag lookup or duplicate-tag
  ranking itself.

#### `SuggestionResolutionObserver`

Owns evidence gathering:

- validate operational-wrapper identity,
- collect tracked changes from the selected wrapper scope,
- downgrade ambiguity to `unobservable`,
- downgrade corrupt metadata to `identity-lost`.

Evidence is subtype-specific. Replace evidence normally contains inserted and
deleted sides; delete-only evidence may be a wrapper-scoped deletion with an
empty mutation range; formatting evidence appears as `Formatted` tracked changes
and unchanged reviewed text.

This module owns epistemology: what can be proved, what cannot be proved, and
what must remain conservative.

Current Phase 4 status:

- `SuggestionResolutionObserver.ts` now exists and owns tracked-change evidence
  gathering from subtype-aware operational wrappers.
- Resolution does not search text: it works from the persisted artifact
  identity, so the weaker fallback search that used to live inside
  `ResolveSuggestionCommand.ts` is gone.

#### `SuggestionResolutionCleanup`

Owns cleanup policy after a confirmed resolution:

- delete the colocated comment when safe,
- delete the resolved comment-only anchor content control when safe,
- delete resolved track-change metadata by exact tag after semantic resolution,
- temporarily disable Track Changes only around metadata deletion so Word does
  not preserve the cleanup itself as a new pending revision,
- tolerate reject-side invalidation where that is expected,
- keep cleanup semantics separate from observation semantics.

Current Phase 4 status:

- `SuggestionResolutionCleanup.ts` now owns comment, comment-only anchor, and
  resolved track-change metadata cleanup policy.
- Track-change metadata cleanup re-locates fresh Content Controls by exact tags:
  `stylistic:track-change:{id}` and
  `stylistic-operational-wrapper:{id}`. It uses `delete(true)` to preserve user
  text, restores the user's previous Track Changes mode immediately afterward,
  and runs before final document-state inspection.
- `TrackedChangeResolutionExecutor.ts` now owns the terminal tracked-change
  mutation step.

This temporary Track Changes toggle is **not** lifecycle ownership. It is a
bounded housekeeping guard around deleting add-in-owned metadata after Word has
already accepted or rejected the native tracked changes.

This exception must remain isolated to cleanup. It does not justify disabling
Track Changes during apply-time operational wrapper creation.

#### `DocumentReviewStateInspector`

Owns the document-derived snapshot before and after resolution. The logic already
exists in function form; the refactor makes the responsibility explicit and
reusable.

Current Phase 4 status:

- `DocumentReviewStateInspector.ts` now owns snapshot construction, empty-state
  fallback, and reject-tolerant post-resolution inspection.

#### `ResolveSuggestionResultFactory`

Owns consistent result shaping, status mapping, and transition derivation. This
keeps the orchestration layer from rebuilding response semantics ad hoc.

Current Phase 4 status:

- `ResolveSuggestionResultFactory.ts` now owns terminal result shaping for
  success, observation failure, and outer-catch error flows.

#### `ResolveSuggestionCommand`

Remains as the workflow entry point, but only as a thin orchestrator. It should
coordinate collaborators, branch between `comment-only` and tracked-change
resolution, and return `SuggestionActionResult`. It must stop being the place
where all Word-specific detail accumulates.

Current Phase 4 status:

- `ResolveSuggestionCommand.ts` is now a thin orchestrator (~200 lines) that
  wires `SuggestionLocator`, `SuggestionResolutionObserver`,
  `SuggestionResolutionCleanup`, `TrackedChangeResolutionExecutor`,
  `DocumentReviewStateInspector`, `ResolveSuggestionResultFactory`, and
  `CommentOnlySuggestionResolver`.
- Accept/reject regression suites stay green after the split, including the
  `cc-not-found` branch that briefly regressed during extraction and was fixed.

---

## 8. Approved architectural constraints for the refactor

The following constraints are now part of the architecture and must guide the
implementation phases.

### 8.1 No big-bang refactor

The new architecture must be introduced in bounded phases. `ApplySuggestionCommand`,
`WordAdapter.navigateToText()`, and `ResolveSuggestionCommand` will not all be
rewritten in one large change. Each phase should move one boundary at a time and
leave the system testable.

### 8.2 Validations come before the refactor

The first implementation step is not business logic. It is architectural guard
work. The project must first add the new validations that prevent boundary drift.
Those validations are allowed to fail against the current codebase, because a
failing validation is evidence that the guard is catching the problem it was
created to detect.

### 8.3 TDD is mandatory for each bounded SDD

Each implementation phase must be test-first, behavior-focused, and limited to a
coherent architectural increment. The project should not open a speculative,
multi-week branch that attempts to finish the whole target architecture in one
shot.

### 8.4 Documentation must move with code

When a bounded phase is implemented, documentation comments in code, diagrams,
and this architecture document must be updated together. The project already paid
the price of architectural drift once. We are not repeating that mistake.

---

## 9. Architectural guards

### 9.1 Guards already in place

The project already enforces several healthy boundaries:

- `lints/no-word-global.grit` prevents direct `Word` usage outside the Word
  adapter boundary.
- `lints/no-adapter-import-in-domain.grit` prevents domain code from importing
  concrete adapters.
- `scripts/checkComplexity.mjs` prevents silent growth of god objects.

These guards remain valid and should stay active.

### 9.2 Additional guards approved for the next phase

The next refactor cycle adds two more categories of protection.

#### A. Concrete text-search implementation guard

Goal: prevent arbitrary consumers from importing concrete text-search
implementations directly when they should depend on a port or on an authorized
orchestrator.

Architectural intent:

- domain and taskpane code must not import `WordTextLocatorAdapter`,
- resolution collaborators should depend on `ITextLocatorPort`,
- only authorized composition points may wire the concrete adapter.

### 9.2.1 Structural naming guard alignment

The file naming guard must evolve with the approved collaborator model. The
target resolution split already names collaborators like:

- `ReplaceIdentityParser.ts`
- `DocumentReviewStateInspector.ts`
- `SuggestionLocator.ts`
- `SuggestionResolutionObserver.ts`
- `TrackedChangeResolutionExecutor.ts`
- `CommentOnlySuggestionResolver.ts`
- `ResolveSuggestionResultFactory.ts`

If the guard only allows legacy suffixes, the architecture document would be
lying and the refactor would be blocked by policy instead of guided by it.

For that reason, the allowed adapter suffix set now includes the collaborator
roles required by the split:

```text
Adapter · Decorator · Command · Builder · Cleanup · Factory · Inspector · Locator · Observer · Parser · Resolver · Executor · Machine · Events · Context · Orchestrator
```

This is not a relaxation toward generic filenames. It is the opposite: a more
explicit architectural vocabulary so future files describe their responsibility
instead of hiding behind vague names.

#### B. Taskpane and workflow consumption guard

Goal: prevent the presentation layer from importing concrete search engines or
Word-specific location helpers.

Architectural intent:

- taskpane should consume ports, mediator workflows, or document services,
- taskpane should not know the concrete search capability internals,
- future UI work must remain insulated from Word-specific search mechanics.

### 9.3 Complexity ratchet implications

The current `ResolveSuggestionCommand.ts` exception exists because the file is
already too large. The refactor should lower the exception cap after the split.
Architectural guards are not just about catching new violations; they are also a
ratchet to force the system toward smaller, clearer modules over time.

---

## 10. Testing strategy implied by the architecture

The architecture is only real if the tests match it.

### 10.1 Adapter contract tests

`WordTextLocatorAdapter` should have focused tests proving the search it sends
to Word and what it returns when Word finds nothing or rejects the text.
`ParagraphTargetLocator` should have focused tests proving the paragraph check,
the n-th-hit rule, the occurrence-count check and the head/tail binding of long
targets. `addressSuggestions` is pure and is tested without Word, one test per
refusal reason.

### 10.2 Resolution collaborator tests

The split resolution modules should be tested by responsibility:

- `SuggestionLocator` tests for artifact selection and ranking,
- `SuggestionResolutionObserver` tests for evidence classification,
- `SuggestionResolutionCleanup` tests for reject-side cleanup tolerance,
- `ResolveSuggestionResultFactory` tests for status/result shaping.

### 10.3 Workflow tests remain essential

Even after the split, `SuggestionResolutionWorkflow`, `ReviewSessionMediator`,
and taskpane-facing tests remain necessary to prove that ambiguous states skip
feedback and render the correct UX.

---

## 11. Key decisions recorded by this update

1. The Word search bug pattern was caused by architectural asymmetry, not by the
   overall hexagonal model.
2. Text search is a technical capability owned by one Word-specific adapter.
3. `ResolveSuggestionCommand` stays as an entry point but must become a thin
   orchestrator with dedicated collaborators.
4. New lint and structural validations are implemented before the main refactor.
5. The refactor will be executed in bounded SDD increments and verified through
   TDD.
6. Documentation and code comments are part of the change, not follow-up chores.

These decisions are approved architectural direction. Future implementation work
should refine the file names and exact APIs, but it should not reverse these
boundaries without an explicit architectural discussion.
