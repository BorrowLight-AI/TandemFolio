# Live session protocol

- Status: Implemented five-format source contract; source-current release projection approved
- Version: `0.3.31`
- Transport: MCP over stdio; MCP App calls proxied by the host
- UI resources: `ui://tandemfolio/editor.html`, `markdown.html`, `xlsx.html`, `pptx.html`, and `pdf.html`
- UI MIME type: `text/html;profile=mcp-app`

The format-owned architecture is documented in
[ADR 0004](../adr/0004-format-owned-operation-registries.md), the
[operation registry contract](operation-registry.md), and the
[implementation plan](../migration/operation-registry-plan.md). This file describes the implemented
revision-guarded transaction-only wire protocol.

## Purpose and authority

This file records what the current source contract implements. Under
[ADR 0003](../adr/0003-complete-community-renderers-and-mcp-parity.md), all five pinned renderer
producer baselines now map every retained state-changing command to typed MCP. R6-01 closes the
shared pinned-source visual, runtime, acknowledgement, memory, resource, package, smoke, license,
and repository gate. The 2026-09-03 source-current full capture restores the missing evidence
and visual provenance. The 2026-09-04 approved recapture has XLSX bootstrap p95
432.5 ms against the fixed 500 ms budget and Markdown small-file open 14.3 ms against 20 ms.
The formal release gate passes and the generated projection is true for all formats;
see the [verification record](../../release/validation.md). Historical projections cannot authorize
a new package.
R6-06 exposes that Registry through bounded summary pages and one-operation detail lookup rather
than returning every schema in one response. R6-07 adds caller request identity, exact revision
guarding, idempotent completed/in-flight replay, pre-dispatch typed validation, and an acknowledged
transaction result without changing renderer authority. R6-08 removes the old `operation` +
`arguments` compatibility Adapter after migrating repository callers and tests. The public tool
schema now requires the complete transaction envelope. R6-09 removes all thirty-six public-era
format-local aliases. Staged-file transport uses canonical format operations, so the Product
Manifest alias set is empty.

The user and Agent edit one mounted format renderer. The renderer owns document state, selection,
and undo/redo. The MCP broker owns session identity, one exclusive active view lease, connection
state, one queued/active command, the last acknowledged revision, the session-scoped request journal,
staged local bytes, opaque recovery transport, and the constrained opaque persistence sink from
[ADR 0011](../adr/0011-session-bound-local-document-persistence.md). [ADR 0010](../adr/0010-immutable-editor-view-leases-and-exact-session-resume.md)
defines the cross-format Session/view identity boundary. [ADR 0012](../adr/0012-exact-document-resume-and-save-target-lifecycle.md)
adds cold-mount identity, exact saved-file recovery, and browser replacement binding invalidation.
[ADR 0013](../adr/0013-cooperative-same-view-handoff.md) permits checkpoint-fenced cooperative
handoff from a hidden owner to a visible replay of its exact Session/view, without force takeover.
[ADR 0014](../adr/0014-user-directed-editor-handoff.md) additionally permits explicit user-directed
cooperation from an owner still reporting active, caps automatic waiting, and prevents yielded
mounts from automatically reclaiming the view.
[ADR 0015](../adr/0015-explicit-pptx-document-replacement.md) distinguishes continuing the same
document from deliberately replacing it inside that Session. `pptx.document.create_blank` accepts
optional boolean `confirmReplace` (default false). The mounted PPTX host rejects an unconfirmed
reset of a named, dirty, or history-bearing document before detaching its Save target. The negative
ACK preserves content, path and revision; it is not permission to auto-retry with confirmation.
An untouched initial blank needs no confirmation. Explicitly confirmed replacement detaches the
old target as before; normal continuation edits and Save retain it. No transport endpoint changes.

The broker never parses or edits an Office document. Local recovery snapshots permitted by ADR 0002 are renderer-produced bytes and become editable only after they are loaded into a mounted renderer.

Only the format show tools declare UI resources. Context, file, capability, and mutation tools must not remount or reparent the iframe.

## Session shape

```ts
interface LiveSession {
  id: string
  format: 'docx' | 'markdown' | 'xlsx' | 'pptx' | 'pdf'
  revision: number
  connected: boolean
  fileName: string | null
  filePath: string | null
  dirty: boolean
  selection: Record<string, unknown> | null
  pending: QueuedCommand[]
}

interface CommandStatus {
  commandId: string
  baseRevision: number
  operation: string
  state: 'queued' | 'active'
}
```

`revision` starts at `0` and advances exactly once after a successful renderer acknowledgement. A negative acknowledgement clears the active command without advancing revision. At most one command may be pending or active. `pending` contains only commands that the renderer has not taken; `office_get_context.command` projects the queued or active command without its arguments.

## Lifecycle

```text
office_get_capabilities
        │
        ▼
office_create_session(resume = none | exact | latest)
        │
format show tool returns (sessionId, viewId) and renders one persistent iframe
        │
editor claims that lease with one immediate poll and current lightweight context
        ▼
connected=true; optional recovery bytes load in the renderer
        │
office_get_context → office_execute(requestId, baseRevision=current, operations=[one])
        │
enqueue wakes one bounded renderer poll → applies → checkpoints when dirty → acknowledges
        ▼
office_execute returns the transaction identity and result.revision=current+1
```

A mounted iframe's `(sessionId, viewId)` pair is immutable. It ignores later show notifications for a
different Session or view; rebinding to a different Session requires teardown and a new mount.
File/Open within the same Session uses the replacement lifecycle below. The Broker grants
the first polling `(viewId, mountId)` an exclusive lease and returns `editor_view_conflict` to a
different mount, including a replay of the same show result in a second iframe. `mountId` is generated
once by the bridge on attach; legacy clients may omit it. After 30 seconds without owner contact an
idle abandoned lease can be reclaimed, but never while a command is queued or active.
Only the lease owner may poll, acknowledge, transfer Session-bound bytes, write recovery, or
disconnect, so tearing down a rejected duplicate cannot mark the healthy view offline.

The renderer registers the show-result handler before starting the MCP App handshake. Show input
alone does not bind or poll because it has no Broker-issued `viewId`; the result must supply both ids.
If `ui/initialize` is rejected while the host is changing responsive panes, the bridge closes that
transport and retries with a fresh MCP App after a bounded one-second attempt and 250 ms delay; the
first successful lease-bearing `office_editor_poll` remains the connection gate.

When the MCP App handshake completes, every format keeps the ext-apps automatic size lifecycle enabled. The SDK reports the iframe's initial width and content height to the host and continues reporting document/body changes through `ResizeObserver`. The renderer yields the initial animation frame so that size notification is sent before its first `office_editor_poll`; after that poll succeeds, it yields one stable layout frame before making the one-time fullscreen request. The host therefore has a mounted size and an active editor session before changing display mode.

The first poll uses `waitMs: 0`. DOCX opens its initial document or creates its blank document before
attaching the command bridge. A queued file then replaces that initialized document. XLSX first awaits its format-owned cold-start commit Promise and
attaches the one-shot R6-05 trace described below. If a user opens a workbook during startup, subsequent
XLSX edits wait for the selected file to finish opening. Their acknowledgements identify that file,
and its native undo stack and Save command include the edits. After bootstrap, the shared DOCX/Markdown/XLSX/
PPTX/PDF Host Bridge keeps one `waitMs: 10000` request pending. Broker enqueue
resolves that waiter immediately;
an empty timeout re-arms it without delay. Transport and structured transient failures use a 500 ms
retry. `session_not_found`, `document_restore_failed`, and non-retryable view conflicts stop polling
and recovery timers and display an explicit retry action. A visible same-view replay can request
handoff with 1/2/4/5-second retry delays; hiding it stops retries, and showing it resumes only before
the 30-second waiting deadline. An explicit **在此继续编辑** attempt retains user intent through
stale inactive hints until restore, failure, or that deadline, without enabling heavy render work.
If an ordinary **重试连接** poll is already in flight, the explicit action upgrades the next retry
instead of being discarded. While that request is pending, both actions are disabled and the status
states that the selected replica is waiting for safe handoff; one click is sufficient.
At that deadline, new automatic attempts stop and the UI exposes an
explicit continuation/retry action; visibility changes do not reset it. A failed handoff also stops
automatic retries until the user explicitly retries. A newer
poll supersedes a lost older waiter, and editor disconnect releases the outstanding waiter. This is
the wakeable bounded-poll contract from [ADR 0006](../adr/0006-wakeable-live-session-command-delivery.md),
not a new public MCP tool or a second document authority.

An already-issued active long poll may receive a command just after its iframe becomes hidden or
occluded. Because browsers may suspend `requestAnimationFrame` in that state, renderer commit waits
use the next animation frame when available and a 250 ms timer fallback otherwise. The fallback
settles only the post-mutation observation boundary; the mounted renderer still performs the native
operation and remains document authority. The bridge can therefore send the operation ACK instead
of leaving the Broker command permanently active and making later handoff preparation fail.

A returning view blocks native pointer/keyboard editing until restoration succeeds; it cannot save
or modify its default blank replica. File location is always visible, including a conflict response,
and distinguishes an absolute bound path from an unsaved document. A hidden owner may cooperate
automatically. **在此继续编辑** explicitly selects a same-view candidate and also requests cooperation
from an owner still reporting active; visibility is not a reliable host-selection signal. Either
path requires blocking input, waiting for pending local persistence, and passing the Broker's idle-command
and idle-upload checks. During prepared handoff, Agent mutations and formal Save are rejected.
A newly committed native checkpoint is required before the exclusive lease moves. The transfer gap
is offline; the candidate then receives one restore command, whose ACK advances the revision before
further edits. A yielded view stops polling and stays locked even when visible again; only explicit
continuation requests editing authority for that mount. Checkpoint failure retains the
old renderer and formal file, discards the handoff's incomplete upload, and requires explicit retry.
An abandoned prepared handoff remains fail-closed because its mutation outcome is uncertain.
If a prepare/commit response is lost, the outgoing mount must obtain a lease-checked abort before
unlocking. If that outcome also cannot be confirmed, it remains locked with **重试连接**. Retry first
reconciles ownership: a confirmed abort resumes the original; a confirmed lease conflict keeps it
suspended and offers **在此继续编辑**. An unconfirmed response never enables a second editable copy.

Before the first nested viewport observation, the bridge uses page visibility as its activity
fallback. After the observation is known, intersection is authoritative: a visible task whose old
editor iframe has left the viewport becomes inactive, while a responsive pinned summary that
transiently reports `document.visibilityState === "hidden"` remains active when its editor still
intersects. Inactivity checkpoints a dirty session once, stops the two-second checkpoint timer, and
suppresses root paint. The root otherwise uses `content-visibility: auto`; its
`contentvisibilityautostatechange` event pauses or resumes renderer-heavy work at the browser's
pre-render boundary. DOCX and Markdown unmount only their document DOM while retaining their TipTap
editor objects and native undo state. DOCX first flushes pending protected-table/textbox edits into
the main ProseMirror document. XLSX zeros its Univer Canvas backing stores and restores them into the
same workbook runtime; PDF clears visible page/thumbnail render sets, cancels page render tasks, and
keeps the same loaded `PDFDocumentProxy`; PPTX releases its mounted workspace Canvas nodes and
reconstructs them from the same `BrowserPresentation` and React state. One bounded long poll remains
active, and no activity transition remounts the iframe or replaces native undo state.

XLSX additionally tracks one workbook-readiness Promise from file selection through parse, initial
visible/preload installation, and the next committed Univer frame. A command arriving during open
waits on that Promise, and a successful XLSX acknowledgement is emitted only after native
selection/history state has settled. This replaces timing luck from the former 500 ms cadence with
an explicit format-owned readiness boundary. Name Box and Go To navigation also await any active
cell edit commit before changing selection, so a late edit completion cannot restore the previous
cell after the host has observed the jump.

Host context is authoritative for display mode. If new host context arrives while a display-mode request is pending, the request's later result is stale and cannot overwrite the newer mode or availability state.

## Public Agent tools

### `office_get_capabilities`

Input:

```ts
{
  format?: 'docx' | 'markdown' | 'xlsx' | 'pptx' | 'pdf'
  view?: 'summary' | 'detail'
  operation?: string
  sessionId?: string
  family?: string
  limit?: number
  cursor?: string | null
}
```

`format` defaults to `docx`; `view` defaults to `summary`. Summary discovery returns release
readiness, display/local-file metadata, and at most twenty schema-free operation summaries. Each
summary contains only `id`, `family`, `summary`, `risk`, `context`, and `effects`, plus
`availability` when `sessionId` is supplied. `family` filters before pagination. `cursor` is the
last canonical operation id from the preceding page, and the response returns `{ limit, total,
nextCursor }`. Every maximum summary page is regression-gated below 8 KiB.

Detail discovery requires one exact canonical `visibility: agent` operation id and returns its
complete generated descriptor, including `inputSchema` and `outputSchema`. It rejects family,
cursor, and limit selectors. Compatibility aliases, internal staged operations, cross-format ids,
and invalid cursors return `invalid_arguments`. Generated descriptors are capped at 64 KiB.

When `sessionId` is present, discovery does not silently remove unavailable operations. It projects
`{ available, reason }`, where reason is `format_mismatch`, `editor_offline`,
`selection_required`, or `null`. Callers should use summary to choose an id, fetch detail for that
one id, then execute only after fresh context confirms the current revision. `ready` remains the
source-fingerprinted release gate defined by ADR 0005, not operation availability.

### `office_create_session`

Input:

```ts
{
  format?: 'docx' | 'markdown' | 'xlsx' | 'pptx' | 'pdf'
  resume?: 'none' | 'exact' | 'latest'
  sessionId?: string
}
```

`format` defaults to `docx` and `resume` defaults to `none`, so ordinary creation always returns an
isolated blank Session. `resume: "exact"` requires `sessionId`: it reuses that same in-memory Session
or stages only its exact `(format, sessionId)` recovery snapshot, falling back to its bound formal
file when no applicable checkpoint remains. Unreadable formal files fail with
`document_restore_failed`. A missing or format-mismatched exact
handle fails instead of selecting another document. `resume: "latest"` is explicit cross-session
disaster recovery and accepts no `sessionId`. The result includes `recoveryAvailable` and `reused`,
but recovery bytes are not returned to the Agent.

### Format show tools

Input: `{ "sessionId": "<uuid>" }` (or optional under `TANDEMFOLIO_HOST_PROFILE=antigravity`,
where an omitted `sessionId` creates a fresh isolated blank session).

Use `office_show_editor` for DOCX, `office_show_markdown_editor` for Markdown, `office_show_xlsx_editor` for XLSX, `office_show_pptx_editor` for PPTX, and `office_show_pdf_editor` for PDF. Each is associated only with its matching resource and returns `{ sessionId, viewId, format, revision }`. Under `TANDEMFOLIO_HOST_PROFILE=antigravity`, the five show tools also advertise `com.google.antigravity/ui.entrypoints: [{ "type": "aux_pane", "title": "TandemFolio · <FORMAT>" }]` so Antigravity opens the live editor in its persistent side pane. The fresh `viewId` is the candidate lease for that one mount. After initial size reporting and the first successful lease-bearing session poll, the renderer requests fullscreen once when supported and provides a manual inline/fullscreen button. A show result does not prove the handshake completed; wait for `office_get_context.connected`.

For a follow-up edit, inspect the recorded exact `sessionId` first. If it is already connected, issue
data operations directly and do not call a show tool again. Show a known Session only when it is
disconnected. After Broker restart, recreate the same handle with `resume: "exact"` before showing it
once; never substitute `latest` for a known document.

### `office_get_context`

Input: `{ "sessionId": "<uuid>" }`.

Returns the last broker-acknowledged lightweight session state. `filePath` is the absolute local
target of the last bound Save, or `null` before persistence; an Export Copy does not change it. DOCX
selection currently uses zero-based ProseMirror `{ from, to, empty }` positions. Complete document
bytes and undo history are never model context. The top-level `command` is `null` when idle. Its
`queued` state means the command still awaits renderer delivery; `active` means the renderer already
took it and the Broker is waiting for the same command's acknowledgement. Therefore `pending: []`
does not imply idle when `command.state` is `active`.

### `office_execute`

Canonical input (the operation id must match the session format):

```json
{
  "sessionId": "<uuid>",
  "baseRevision": 4,
  "requestId": "<caller-generated-id>",
  "operations": [
    {
      "id": "markdown.text.replace_selection",
      "arguments": { "text": "replacement" }
    }
  ]
}
```

`requestId` is 1–128 characters and is scoped to the live session. `operations` currently contains
exactly one canonical Agent-visible Registry id: no format yet declares a multi-operation native
atomic/undo grouping. The Broker validates the structural envelope, request identity, connection,
exact revision, canonical id, exact input schema, current required context, and one-command rule
before enqueue. Success is renderer acknowledgement, not queue acceptance:

```json
{
  "ok": true,
  "transaction": {
    "transactionId": "<uuid>",
    "requestId": "<caller-generated-id>",
    "baseRevision": 4
  },
  "result": {
    "revision": 5,
    "operations": [
      {
        "id": "markdown.text.replace_selection",
        "result": {}
      }
    ]
  }
}
```

One positive acknowledgement advances the shared revision exactly once. A renderer failure returns
an MCP error with its typed code and does not advance revision.

An exact replay uses structural JSON identity, so object-key order does not matter. A replay of an
in-flight request joins the same execution; a replay of a completed request returns the same
response and `transactionId` without dispatch, even though its original `baseRevision` is now
stale. Reusing the same request id with a changed base revision, operation, or arguments returns
`request_reused`. Validation failures before enqueue do not reserve the request id.

The bundled TandemFolio Skill treats a request to create a new deliverable as authorization to
invoke the matching canonical `*.document.save` operation once after the first complete successful
generation pass. It refreshes context, uses a new request id for that persistence transaction, then
verifies the resulting `filePath`. In an embedded editor this uses the app-only local persistence
protocol; standalone browser mode may still require a file-picker permission. This client convention
does not turn a recovery snapshot into a saved delivery and does not automatically save every later
edit or an existing document opened only for inspection/editing.

`command_timeout` limits one tool caller's wait; it is not a final transaction outcome. The Broker
keeps the underlying command, request record, and any staged local bytes alive until the renderer
acknowledges or rejects it. Retry only the exact same envelope and request id. A later exact replay
returns the final acknowledged response without redispatch. Its structured error includes
`transaction: { requestId, state: "in_flight", retry: "exact_replay" }` so callers do not invent a
new request id or split the mutation while the outcome remains unknown.

The retired `{ sessionId, baseRevision, operation, arguments }` form fails MCP input validation
before renderer dispatch because `requestId` and `operations` are required. `office_execute`
accepts exact canonical Agent-visible ids only. The five retained `open_local_file` compatibility
aliases are internal staged-file transports and are not reachable through this tool.

### `office_open_local_file`

Input:

```json
{ "sessionId": "<uuid>", "baseRevision": 0, "path": "/absolute/path/document.docx" }
```

The local server validates the absolute path and session-format extension and stages bytes under a session-scoped opaque id. Markdown, DOCX, XLSX, PPTX, and PDF queue their format-owned internal canonical `*.document.load_staged` operation. The shared host bridge recognizes canonical ids and their legacy transport aliases, reads bounded chunks, and supplies hydrated bytes to the renderer's existing format-owned load pipeline. Internal load operations are not advertised and cannot be called through `office_execute`. The tool waits for the same acknowledgement contract as `office_execute`. After acknowledgement the Broker binds future Save operations from that Session to the exact opened path. The path is visible as `office_get_context.session.filePath`; bytes are never placed in model context.

### `office_merge_local_workbook`

Input:

```json
{ "sessionId": "<xlsx-session>", "baseRevision": 4, "path": "/absolute/path/source.xlsx" }
```

The Broker accepts this tool only for an XLSX Session, validates and stages one absolute `.xlsx`
path, and queues internal `xlsx.workbook.merge_staged`. The shared bridge hydrates bounded chunks;
the mounted renderer appends every source worksheet through Univer commands and its existing save
journal. Sheet names are deduplicated case-insensitively, formulas import as cached values, and the
acknowledgement reports the final created names. The current workbook's Save target remains bound.

## App-only transport tools

These tools use `_meta.ui.visibility: ["app"]`:

- `office_editor_poll` requires app-only `sessionId` and `viewId`, with optional lightweight file,
  dirty, selection, startup-trace, and wait fields. `waitMs` defaults to `0` and is bounded to
  `0..10000`. Its first call claims the Session's view lease, synchronizes lightweight context, and
  atomically delivers its command immediately or by waking the Session's single pending waiter.
  `startupTrace` is accepted only as the strict XLSX shape below; the Broker validates and discards
  it rather than storing document or telemetry state.
  Current bridges also send `mountId`, `format`, and `coldStart`. After broker restart, `format`
  permits exact-session lookup only, never latest recovery. A cold mount receives one native
  `*.document.load_staged` before its blank context can overwrite restored context; an already-warm
  mounted renderer (`coldStart: false`) stays authoritative. Responses include `filePath` and an
  optional `restoreCommandId`; native restore or byte-hydration failures are negatively acknowledged
  and stop the bridge rather than accepting a blank document.
  `active?: boolean` requests cooperative handoff only for a visible same-view replay. A conflict
  response includes `filePath`; eligible waits include `retryAfterMs: 1000`. The owner receives
  `handoffRequest?: string` (an opaque request id) and `handoffRequestedByUser: boolean`.
  A candidate sends `activateView: true` only for **在此继续编辑**; this selects that exact mount and
  asks the owner to cooperate even if active. An unprepared older candidate can be replaced by this
  explicit selection, but an automatic waiter cannot redirect it and a prepared request is never
  retargeted. Different Session/view identities are still rejected. Failed attempts return `handoffFailed: true`
  without an automatic retry hint; `retryHandoff: true` on a manually requested candidate poll resets
  that failure. Candidates renew a 15-second request window; an unprepared abandoned request expires.
- `office_editor_handoff` requires `{ sessionId, viewId, mountId, handoffId, action }`, with
  `action: "prepare" | "commit" | "abort"`. It is app-only and validates the old owner's lease
  inside the Session's persistence queue. Prepare rejects queued/active commands and pending
  document/recovery uploads. Commit accepts only a fresh checkpoint committed after preparation,
  transfers the lease, and queues exact native restoration. Abort releases preparation, discards
  its incomplete recovery upload, and records failure for the candidate. It never writes a formal
  document or grants a new arbitrary path. Even an abort with no remaining preparation checks the
  current owner lease, allowing uncertain transport outcomes to be reconciled without force takeover.
  All five formats use the same endpoint.
- `office_editor_acknowledge` carries the same `sessionId` and `viewId`, then accepts `ok: true` plus
  the next revision/context, or `ok: false` plus `unsupported_operation`, `invalid_arguments`, or
  `execution_failed`. Successful acknowledgements may include app-only hydration, execution, and
  optional trace timing; the host combines these renderer-local durations with queue/poll and
  acknowledgement timestamps without exporting telemetry. The trace is a strict
  operation-discriminated object rather than an open phase map. The bridge retains an unconfirmed
  acknowledgement and retries it before polling another command. The Broker accepts an exact
  duplicate of the last settled acknowledgement, covering a response lost after server commit.

For internal `markdown.document.load_staged`, the optional trace has this exact shape:

```json
{
  "operation": "markdown.document.load_staged",
  "phases": {
    "decodeMs": 0,
    "parseMs": 0,
    "tiptapStateInstallMs": 0,
    "reactCommitMs": 0
  }
}
```

`decodeMs` covers staged bytes to UTF-8; `parseMs` covers document-envelope normalization and
Markdown-to-TipTap JSON; `tiptapStateInstallMs` covers mounted ProseMirror state/view installation;
and `reactCommitMs` covers the final filename/frontmatter/dirty/status React layout commit. Every
phase is a bounded non-negative millisecond duration. A positive staged-load acknowledgement is
sent only after that commit is observable. The trace contains no content, path, or remote telemetry.

The first successful XLSX poll may additionally carry this exact one-shot trace:

```json
{
  "operation": "xlsx.editor.cold_start",
  "phases": {
    "bootstrapMs": 0,
    "univerCreateMs": 0,
    "worksheetInstallMs": 0,
    "firstCommitMs": 0
  },
  "bootstrapPhases": {
    "resourceReceiveMs": 0,
    "moduleGraphReadyMs": 0,
    "reactMountMs": 0
  }
}
```

`bootstrapMs` covers iframe navigation through entry into the Univer-creation effect;
`univerCreateMs` covers retained preset registration; `worksheetInstallMs` covers initial workbook
and worksheet installation; and `firstCommitMs` covers remaining integration through an active
workbook, active sheet, and observable canvas. Durations are bounded and non-negative, and their
sum cannot exceed the host cold-start measurement. The three `bootstrapPhases` partition
`bootstrapMs` into HTML resource receipt, initial entry-module graph readiness, and entry-to-React
mount; their sum equals the aggregate within measurement precision. A transport failure retains
the trace for the retry; the first successful poll consumes it. Later polls omit it. See
[ADR 0008](../adr/0008-traced-bounded-xlsx-cold-start.md) and
[ADR 0009](../adr/0009-self-contained-deferred-xlsx-bootstrap.md).

- `office_editor_disconnect` marks the session offline on teardown only when the supplied `viewId`
  owns that Session's active lease.
- `office_editor_read_file_chunk` reads at most 256 KiB from a session-owned staged file.
- `office_editor_read_local_asset_chunk` reads at most 256 KiB from a session-bound Markdown asset root; only validated PNG/JPEG/GIF bytes are admitted.
- `office_editor_read_font_chunk` lazily reads allowlisted bundled font assets without inflating the initial editor HTML.
- `office_editor_begin_recovery`, `office_editor_write_recovery_chunk`, and `office_editor_commit_recovery` atomically persist renderer-produced recovery bytes.
- `office_editor_begin_document_save`, `office_editor_write_document_save_chunk`,
  `office_editor_commit_document_save`, and `office_editor_abort_document_save` transfer at most
  256 MiB of renderer-produced document bytes. Begin validates format extension, size, mode, and the
  active view lease; writes require exact ordered offsets; commit flushes and atomically renames the
  temporary file. `save` overwrites the Session binding, `save-as` writes and rebinds a collision-safe
  file, and `export-copy` writes without rebinding.
- Under ADR 0016, Markdown begin requests may also declare up to 128 relative companion image files.
  Each companion uses its own ordered offset stream inside the same 256 MiB budget. The Broker treats
  all payloads as opaque bytes, rejects traversal and conflicting existing files, commits companions
  before the document, and rolls back new companions when the document cannot commit. Later saves may
  collect only content-addressed files owned by that live Session whose bytes still match the name.
- `office_editor_reset_document` invalidates the owner Session's Save binding, outstanding document
  uploads, and old recovery before a browser-selected file or a new blank document replaces content.
  It rejects active commands, except the exact owning `pptx.document.create_blank` command supplied
  as `commandId`. The bridge waits for any save/checkpoint, detaches, runs native replacement,
  forces a checkpoint even for a clean import, and only then resumes command execution. It never
  obtains a source absolute path from a browser `File` or writes document content itself.

Every Session-bound app-only endpoint carries the show result's `viewId` and the bridge's `mountId`: poll, acknowledgement,
disconnect, document persistence, recovery upload, staged-file reads, and local-asset reads all
validate the same lease.
Bundled-font reads are format resources rather than Session state and therefore carry no lease.

Dirty Agent mutations checkpoint before successful acknowledgement. All five renderers expose a
monotonic persisted-state recovery version to the Host Bridge. A successfully stored version,
including one carried by an Agent acknowledgement, is not serialized again until the renderer
reports a newer version. DOCX includes direct UI document-design state and pending protected
sub-editor input; Markdown tracks TipTap/frontmatter changes; XLSX tracks its workbook edit journal;
PPTX tracks retained history; PDF tracks page, annotation, form, metadata, text, and image edits.

Recovery is bounded to 256 MiB per snapshot, retains at most one current snapshot per
format/session pair and expires after seven days. A committed bound Save invalidates older recovery
and outstanding recovery uploads; Export Copy does not. Binding changes, resets, and commits are
ordered per Session so late old uploads cannot resurrect retired content. `resume: "exact"` stages
the named Session's checkpoint or bound saved file;
`resume: "latest"` explicitly selects the newest unexpired snapshot for the requested format and is
never used implicitly.
Temporary uploads are renamed atomically and incomplete temporary files are removed.

For a newly generated document, the default bound target uses
`~/Documents/TandemFolio/<format>-<session-hash>/<file-name>`, automatically redirecting to a
sibling root (`~/Documents/TandemFolio-Documents/<format>-<session-hash>/<file-name>`, or `-2`,
etc.) if the default directory already contains non-output files such as a source checkout or
release bundle. Set `TANDEMFOLIO_OUTPUT_DIR` on the MCP server to choose another output root
verbatim. An explicitly opened local file is the bound target for normal Save. Bindings are persisted by exact Session id under the
configured state directory so a broker restart cannot silently select another task's artifact.
All five embedded editors display the committed absolute destination in a collapsible “文件位置”
panel with copy/select fallback. Export Copy labels its output separately without rebinding. A
browser-selected replacement has no trusted absolute source path: its first Save gets a new
collision-safe output target, even if its name matches the previously opened document.

## Implemented format operations

### DOCX

| Operation                                    | Arguments                                                                         | Effect                                                                            |
| -------------------------------------------- | --------------------------------------------------------------------------------- | --------------------------------------------------------------------------------- |
| `docx.block.delete`                          | `{ target }`                                                                      | Deletes matching blocks through one native transaction.                           |
| `docx.block.move`                            | `{ blockIndexes, afterBlockIndex }`                                               | Moves blocks in document order through one native transaction.                    |
| `docx.image.insert`                          | `{ path, afterBlockIndex, widthPx, heightPx, alignment }`                         | Stages and inserts a bounded local image at a stable block boundary.              |
| `docx.image.insert_staged` internal          | `{ blobId, name, size, data, afterBlockIndex, widthPx, heightPx, alignment }`     | Hydrates validated image bytes into one native image node.                        |
| `docx.image.remove`                          | `{ imageBlockIndex }`                                                             | Removes one exact image while preserving a non-empty document.                    |
| `docx.image.replace`                         | `{ path, imageBlockIndex, widthPx, heightPx }`                                    | Replaces one indexed image with explicit final geometry.                          |
| `docx.image.replace_staged` internal         | `{ blobId, name, size, data, imageBlockIndex, widthPx, heightPx }`                | Hydrates replacement bytes into the original/native image route.                  |
| `docx.image.set_crop`                        | `{ imageBlockIndex, left, top, right, bottom }`                                   | Sets or resets non-destructive source crop insets for one image.                  |
| `docx.image.set_margin_position`             | `{ imageBlockIndex, horizontal, vertical }`                                       | Sets one original image to a named margin-relative preset.                        |
| `docx.image.set_offset_position`             | `{ imageBlockIndex, wrap, offsetXEmu, offsetYEmu }`                               | Sets explicit floating wrap and signed EMU offsets for one image.                 |
| `docx.image.set_transform`                   | `{ imageBlockIndex, rotationDegrees, flipHorizontal, flipVertical }`              | Sets complete final rotation and mirror state for one image.                      |
| `docx.image.set_wrap`                        | `{ imageBlockIndex, wrap }`                                                       | Sets retained floating wrap or explicit inline state.                             |
| `docx.image.update`                          | `{ target, properties, fields }`                                                  | Updates image size/alignment through the retained image command.                  |
| `docx.list.apply`                            | `{ target, kind }`                                                                | Applies bullet/ordered formatting through one native transaction.                 |
| `docx.list.remove`                           | `{ target }`                                                                      | Converts matching list items to body paragraphs in one transaction.               |
| `docx.list.set_level`                        | `{ target, level }`                                                               | Sets an absolute `0..8` list level through shared bounds.                         |
| `docx.list.apply_preset`                     | `{ target, levels }`                                                              | Creates and applies a bounded 1–9-level numbering definition.                     |
| `docx.list.restart`                          | `{ blockIndex, start }`                                                           | Restarts one stable list anchor from an explicit bounded value.                   |
| `docx.list.continue`                         | `{ blockIndex, previousBlockIndex }`                                              | Continues one list from an explicitly identified earlier list block.              |
| `docx.history.undo`                          | `{}`                                                                              | Undoes one available entry in the mounted native TipTap history.                  |
| `docx.history.redo`                          | `{}`                                                                              | Redoes one available entry in the mounted native TipTap history.                  |
| `docx.paragraph.set_style`                   | `{ target, style, fields }`                                                       | Applies bounded paragraph geometry, line modes, and tab stops.                    |
| `docx.paragraph.set_direction`               | `{ target, direction }`                                                           | Sets LTR/RTL with shared logical alignment-flip semantics.                        |
| `docx.text.insert`                           | `{ "text": string (1..65536 Unicode chars) }`                                     | Inserts at the active caret/selection; the symbol palette shares this action.     |
| `docx.text.replace_selection`                | `{ "text": string }`                                                              | Replaces the active selection.                                                    |
| `docx.text.replace_all`                      | `{ containsText, replaceText, matchCase? }`                                       | Replaces matching text in one native whole-document transaction.                  |
| `docx.text.clear_character_format`           | `{ range }`                                                                       | Clears selected marks through the retained Ribbon's shared helper.                |
| `docx.text.set_character_format`             | `{ range, format, fields }`                                                       | Sets exact selected marks/font/size/color through a shared helper.                |
| `docx.text.set_character_style`              | `{ range, styleId }`                                                              | Applies a current-document character style through the shared helper.             |
| `docx.text.set_link`                         | `{ range, href, text }`                                                           | Inserts, updates, or removes one bounded exact-range hyperlink.                   |
| `docx.bookmark.set`                          | `{ blockIndex, name, enabled }`                                                   | Sets one bounded unique top-level bookmark to an explicit final state.            |
| `docx.note.insert`                           | `{ range, kind, noteId, text }`                                                   | Inserts an Undo-owned bounded footnote/endnote marker and body at an exact range. |
| `docx.note.update`                           | `{ kind, noteId, text }`                                                          | Sets bounded final note text by stable ID through the same Undo-owned atoms.      |
| `docx.note.delete`                           | `{ kind, noteId }`                                                                | Deletes one stable note and renumbers same-kind references in one Undo unit.      |
| `docx.source.upsert`                         | `{ source }`                                                                      | Adds or replaces a bounded source by stable tag through an Undo-owned snapshot.   |
| `docx.citation.insert`                       | `{ range, sourceTag, displayText }`                                               | Inserts bounded display text for one existing source at an exact inline range.    |
| `docx.bibliography.insert`                   | `{ afterBlockIndex, heading, entries }`                                           | Inserts explicit source-backed bibliography blocks after one stable boundary.     |
| `docx.caption.insert`                        | `{ afterBlockIndex, label, number, text }`                                        | Inserts one explicit dirty SEQ caption after a stable block boundary.             |
| `docx.index.mark`                            | `{ range, term }`                                                                 | Attaches one bounded hidden XE marker to an exact inline range.                   |
| `docx.index.insert`                          | `{ afterBlockIndex, label, terms }`                                               | Inserts one explicit cached INDEX field after a stable block boundary.            |
| `docx.comment.add`                           | `{ range, comment }`                                                              | Adds explicit comment metadata and exact-range anchors in one Undo unit.          |
| `docx.comment.reply`                         | `{ parentId, comment }`                                                           | Adds an explicit reply on every stable parent anchor in one Undo unit.            |
| `docx.comment.set_resolved`                  | `{ id, resolved }`                                                                | Sets parent/reply resolved state to one explicit final boolean.                   |
| `docx.cross_reference.insert`                | `{ range, bookmarkName, displayText }`                                            | Inserts one exact REF field targeting an existing bounded bookmark.               |
| `docx.field.insert`                          | `{ range, instruction, displayText }`                                             | Inserts one finite generic field with explicit cached display text.               |
| `docx.field.update`                          | `{ updates: [{ range, instruction, displayText }] }`                              | Updates bounded exact generic-field caches in one native Undo transaction.        |
| `docx.text.set_style`                        | `{ target, style, fields }`                                                       | Applies or clears masked text formatting in one native transaction.               |
| `docx.text.transform_case`                   | `{ range, mode }`                                                                 | Applies one of four case modes through a shared mapped transaction.               |
| `docx.paragraph.set_heading_level`           | `{ target, level }`                                                               | Promotes/demotes matching blocks through one native transaction.                  |
| `docx.toc.insert`                            | `{ afterBlockIndex }`                                                             | Inserts TOC field blocks generated from current headings.                         |
| `docx.toc.refresh`                           | `{ tocBlockIndex, entries }`                                                      | Replaces one exact TOC field region with bounded explicit final entries.          |
| `docx.table.insert`                          | `{ afterBlockIndex, rows, columns }`                                              | Inserts a bounded native table at a stable top-level boundary.                    |
| `docx.table.delete`                          | `{ tableBlockIndex }`                                                             | Deletes one explicitly indexed top-level native table.                            |
| `docx.table.insert_rows`                     | `{ tableBlockIndex, rowIndex, count }`                                            | Inserts bounded rows at an explicit rowspan-aware table boundary.                 |
| `docx.table.delete_rows`                     | `{ tableBlockIndex, rowIndex, count }`                                            | Deletes a bounded proper subset of rows from an explicit index.                   |
| `docx.table.insert_columns`                  | `{ tableBlockIndex, columnIndex, count }`                                         | Inserts bounded columns at an explicit span-aware table boundary.                 |
| `docx.table.delete_columns`                  | `{ tableBlockIndex, columnIndex, count }`                                         | Deletes a bounded proper subset of logical columns.                               |
| `docx.table.merge_cells`                     | `{ tableBlockIndex, topRow, leftColumn, bottomRow, rightColumn }`                 | Merges one exact half-open logical-cell rectangle.                                |
| `docx.table.split_cell`                      | `{ tableBlockIndex, rowIndex, columnIndex }`                                      | Splits the merged cell covering one exact logical coordinate.                     |
| `docx.table.set_cell_format`                 | `{ tableBlockIndex, topRow, leftColumn, bottomRow, rightColumn, format, fields }` | Sets masked fill/alignment over one exact cell rectangle.                         |
| `docx.table.set_cell_borders`                | `{ tableBlockIndex, topRow, leftColumn, bottomRow, rightColumn, mode, border }`   | Applies all/outer/inner/none, one selected edge, or whole-table inside H/V through the native border transaction. |
| `docx.table.set_style`                       | `{ tableBlockIndex, styleId }`                                                    | Sets or clears one current-document table style identity.                         |
| `docx.table.set_row_height`                  | `{ tableBlockIndex, rowIndex, count, heightTwips }`                               | Sets or clears height over one bounded physical-row interval.                     |
| `docx.table.set_column_widths`               | `{ tableBlockIndex, widthsPx }`                                                   | Replaces one complete bounded logical-column width vector.                        |
| `docx.document.insert_page_break`            | `{ afterBlockIndex }`                                                             | Inserts a native page-break paragraph at a stable block boundary.                 |
| `docx.section.insert_break`                  | `{ afterBlockIndex, startType }`                                                  | Inserts an Undo-owned section break with a finite start type.                     |
| `docx.section.set_orientation`               | `{ sectionIndex, orientation }`                                                   | Sets portrait/landscape through the Undo-owned section journal.                   |
| `docx.section.set_margins`                   | `{ sectionIndex, margins }`                                                       | Sets four bounded twip margins while preserving positive body area.               |
| `docx.section.set_page_size`                 | `{ sectionIndex, widthTwips, heightTwips }`                                       | Sets bounded actual page axes and derives orientation.                            |
| `docx.shape.insert`                          | `{ afterBlockIndex, preset, widthEmu, heightEmu }`                                | Inserts one of 104 filled presets at a stable block boundary.                     |
| `docx.line.insert`                           | `{ afterBlockIndex, kind, widthEmu, heightEmu }`                                  | Inserts one of five stroke-only line/connector kinds.                             |
| `docx.textbox.insert`                        | `{ afterBlockIndex, widthEmu, heightEmu }`                                        | Inserts an empty textbox at a stable block boundary.                              |
| `docx.textbox.set_content`                   | `{ objectBlockIndex, textboxIndex, paragraphs, heightPx }`                        | Replaces one exact nested textbox with bounded rich paragraphs/final height.      |
| `docx.chart.insert`                          | `{ afterBlockIndex, kind, title, categories, series, widthPx, heightPx }`         | Inserts one bounded data-backed chart with explicit final extent.                 |
| `docx.chart.update`                          | `{ chartBlockIndex, patch, fields }`                                              | Updates masked existing title/category/series cache slots.                        |
| `docx.equation.insert`                       | `{ placement, latex, afterBlockIndex, from, to }`                                 | Inserts bounded LaTeX at an exact block boundary or inline range.                 |
| `docx.equation.update`                       | `{ placement, mode, latex, tokens, equationBlockIndex, from, to }`                | Rebuilds exact LaTeX or preserves one block equation's token shape.               |
| `docx.object.set_size`                       | `{ objectBlockIndex, widthPx, heightPx }`                                         | Sets one shape, line, textbox, or chart to an explicit bounded size.              |
| `docx.object.set_offset_position`            | `{ objectBlockIndex, wrap, offsetXEmu, offsetYEmu }`                              | Sets one textbox-backed drawing to an explicit floating anchor.                   |
| `docx.object.set_style`                      | `{ objectBlockIndex, style, fields }`                                             | Sets masked nullable fill/outline final state on one drawing.                     |
| `docx.object.remove`                         | `{ objectBlockIndex }`                                                            | Removes one exact drawing, chart, diagram, or block equation.                     |
| `docx.section.set_columns`                   | `{ sectionIndex, count, spacingTwips }`                                           | Sets exact bounded column count and gap with positive text width.                 |
| `docx.section.set_page_border`               | `{ sectionIndex, enabled }`                                                       | Sets explicit page-border state through the section journal.                      |
| `docx.section.set_different_first_page`      | `{ sectionIndex, enabled }`                                                       | Sets indexed `w:titlePg` state through the section journal.                       |
| `docx.document.set_different_odd_even_pages` | `{ enabled }`                                                                     | Sets document-wide odd/even header-footer variants through native history.        |
| `docx.section.set_page_numbering`            | `{ sectionIndex, format, start }`                                                 | Sets bounded page-number format and nullable start through the section journal.   |
| `docx.header_footer.set_text`                | `{ sectionIndex, kind, variant, text }`                                           | Sets explicit header/footer variant text through the Undo-owned content journal.  |
| `docx.header_footer.set_page_number`         | `{ sectionIndex, kind, variant, enabled, alignment }`                             | Sets or removes canonical PAGE placement through the content journal.             |
| `docx.header_footer.set_paragraphs`          | `{ sectionIndex, kind, variant, paragraphs }`                                     | Sets bounded rich paragraphs with styled text and PAGE/NUMPAGES tokens.           |
| `docx.header_footer.insert_image` | `{ sectionIndex, kind, variant, path, widthPx, heightPx, alignment }` | Inserts a local PNG, JPEG or GIF in its own paragraph before the existing header or footer content. |
| `docx.header_footer.insert_image_staged` internal | `{ sectionIndex, kind, variant, blobId, name, size, data, widthPx, heightPx, alignment }` | Resolves the staged image in the mounted editor and creates one native Undo entry. |
| `docx.document.save`                         | `{}`                                                                              | Runs the DOCX surgical-save pipeline and browser host save behavior.              |
| `docx.document.load_staged` internal         | `{ blobId, name, size, data }`                                                    | Loads host-hydrated DOCX bytes without a recovery checkpoint.                     |

The DOCX operations in the table come from the generated registry. R6-09 retires the
legacy `insert_text`, `replace_selection`, and `save` aliases. `open_local_file` remains only as the
internal staged-load transport alias and stays outside public discovery and transaction dispatch.
The staged-load descriptor is also hidden from Agent
discovery and rejected through direct `office_execute`; `office_open_local_file` is its public
transport entry. The Broker transforms `docx.image.insert`, `docx.image.replace` and `docx.header_footer.insert_image`
into their hidden staged counterparts; binary bytes are chunk-hydrated only inside the mounted
renderer and never appear in public execution arguments. A successful save returns
`{ "saved": true, "fileName": string }`, acknowledges a clean document, and clears the stored DOCX
recovery snapshot; failure returns `execution_failed`. Replace-all is case-sensitive unless
`matchCase` is `false`; success returns its summary plus matched/changed block counts and protected
or tracked-deleted skip counts, checkpoints dirty recovery, and advances one revision. Empty search
text is rejected without mutation. Heading-level changes accept the existing DOCX target fields
(`nodeType`, `headingLevel`, `containsText`, `matchCase`, `blockIndexes`, and `scope`) and a level
from 0 through 6; success returns summary plus matched/changed/protected counts, checkpoints dirty
recovery, and advances one revision. The Broker rejects invalid enum, item, and numeric-bound input,
while a target with no condition is rejected at the renderer without mutation. Block deletion uses
the same DOCX target schema, returns
matched/changed/protected/tracked-deleted counts, and leaves one empty paragraph when every block is
deleted. It is high risk, undoable, recovery-checkpointed, and revision guarded. Conditionless
targets are rejected without mutation. Both list operations reuse the same target schema. List
application accepts only `bullet | ordered`, lazily allocates a renderer numbering definition when
a block actually changes, preserves text, and treats the same kind as a no-op without replacing its
numId. List removal converts only matching list items to body paragraphs. Both return
matched/changed/protected counts and remain medium risk with one native undo. Text and paragraph
style updates use non-empty field masks; nullable style values clear only the named properties.
Block moves require at least one source index, preserve source order, and are high risk. Image
updates preserve proportional scaling when only one dimension is supplied. TOC insertion reads the
mounted heading state and creates the retained field-block representation. The former
`batch_update` capability and renderer route have been removed; an attempted call is unsupported
rather than dispatched through a compatibility executor.

### Markdown

Markdown owns 25 generated Registry operations: twenty-three public text/selection/mark, block/list,
table/divider, image, formula, zoom, frontmatter, history, persistence/output/preference operations
plus two internal staged document/image routes. Exact schemas are returned by `office_get_capabilities`;
the format-owned retained-command mapping requires every descriptor to belong to a retained UI,
typed ingress, or native-input family.

R6-09 retires the legacy `save`, `insert_text`, and `replace_selection` aliases; capability
discovery and renderer execution accept only canonical public ids. `open_local_file` remains only
as the internal staged-load transport alias. A successful save returns
`{ "saved": true, "fileName": string }`; cancellation or
failure returns `execution_failed` without a positive acknowledgement.

Internal `markdown.document.load_staged` additionally publishes the four-stage app-only trace
defined above. The same operation still installs the retained TipTap state, awaits the final React
commit, hydrates display-only local assets, and advances the shared session revision exactly once.

Context includes the active TipTap selection, bounded selected text, and active block type.
Frontmatter, original line endings, BOM state, trailing-newline behavior, browser/MCP local-image
hydration, and DOCX export are handled by format-owned layers. The complete mapping and evidence
are in [`../migration/markdown-capability-inventory.md`](../migration/markdown-capability-inventory.md).

### XLSX

| Operation                                  | Arguments                                                                             | Effect                                                                                                                               |
| ------------------------------------------ | ------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| `xlsx.cell.set_value`                      | `{ "sheet": string, "address": string, "value": scalar }`                             | Changes one cell in the named worksheet.                                                                                             |
| `xlsx.range.set_values`                    | `{ "sheet": string, "range": string, "values": scalar[][] }`                          | Writes a bounded non-empty scalar matrix whose dimensions exactly match the target range, then activates it.                         |
| `xlsx.range.set_text_style`                | `{ "sheet", "range", "style", "fields" }`                                             | Explicitly sets bold, italic, underline, or strike fields as one Univer range mutation.                                              |
| `xlsx.range.set_alignment`                 | `{ "sheet", "range", "alignment", "fields" }`                                         | Explicitly sets masked horizontal, vertical, wrap, indent, and rotation fields in one mutation.                                      |
| `xlsx.range.set_font`                      | `{ "sheet", "range", "font", "fields" }`                                              | Explicitly sets or clears masked font family, size, and color fields in one mutation.                                                |
| `xlsx.range.set_fill`                      | `{ "sheet", "range", "color" }`                                                       | Sets or clears a bounded `#RRGGBB` range fill.                                                                                       |
| `xlsx.range.set_border`                    | `{ "sheet", "range", "border" }`                                                      | Sets or clears an exact border preset through Univer's native range border route.                                                    |
| `xlsx.range.apply_cell_style`              | `{ "sheet", "range", "preset" }`                                                      | Applies one bounded built-in cell-style preset as one native range mutation.                                                         |
| `xlsx.range.set_number_format`             | `{ "sheet", "range", "pattern" }`                                                     | Assigns one explicit 1–255-character number-format pattern through the native range route.                                           |
| `xlsx.range.merge`                         | `{ "sheet", "range", "mode" }`                                                        | Applies `cells`, `across`, `center`, or `unmerge`; center preserves the retained two-step UI behavior.                               |
| `xlsx.range.clear`                         | `{ "sheet", "range", "scope" }`                                                       | Clears `contents`, `formats`, or `all` through the native range facade.                                                              |
| `xlsx.range.copy_values`                   | `{ "sourceSheet", "sourceRange", "destinationSheet", "destinationRange" }`            | Copies computed scalar values between equal-shape ranges of at most 20,000 cells through one native undoable write.                  |
| `xlsx.range.copy_formulas`                 | `{ "sourceSheet", "sourceRange", "destinationSheet", "destinationRange" }`            | Copies formulas with translated references and scalar cells between equal-shape ranges through one native undoable write.            |
| `xlsx.range.copy_formats`                  | `{ "sourceSheet", "sourceRange", "destinationSheet", "destinationRange" }`            | Replaces cell formats between equal-shape ranges through one native Undo unit without changing destination values or formulas.       |
| `xlsx.range.copy_without_borders`          | `{ "sourceSheet", "sourceRange", "destinationSheet", "destinationRange" }`            | Copies cells and non-border formats between bounded equal-shape ranges while retaining destination borders in one native Undo unit.  |
| `xlsx.range.fill`                          | `{ "sheet", "range", "direction" }`                                                   | Fills `down` or `right` after activating an explicit range with a destination row or column.                                         |
| `xlsx.range.sort`                          | `{ "sheet", "range", "direction" }`                                                   | Sorts an explicit range by its first column in ascending or descending order.                                                        |
| `xlsx.range.sort_custom`                   | `{ "sheet", "range", "keys", "hasHeader" }`                                           | Sorts by unique in-range A1 column keys with an explicit header flag.                                                                |
| `xlsx.range.remove_duplicates`             | `{ "sheet", "range", "hasHeader" }`                                                   | Removes duplicate rows, keeps the first occurrence, and reports the removed count.                                                   |
| `xlsx.range.set_filter`                    | `{ "sheet", "range", "enabled" }`                                                     | Sets the explicit final AutoFilter state for a range through native filter commands and shared Undo.                                 |
| `xlsx.range.clear_filter_criteria`         | `{ "sheet", "range" }`                                                                | Clears all criteria while retaining the exact AutoFilter range through native Undo.                                                  |
| `xlsx.range.set_filter_values`             | `{ "sheet", "range", "column", "values", "includeBlank" }`                            | Sets a bounded value-list criterion on one absolute filter column.                                                                   |
| `xlsx.range.set_custom_filter`             | `{ "sheet", "range", "column", "conjunction", "conditions" }`                         | Sets one or two bounded custom conditions on one absolute filter column.                                                             |
| `xlsx.formula.insert_aggregate`            | `{ "sheet", "range", "function" }`                                                    | Inserts one bounded aggregate formula below each selected column after the streaming safety gate.                                    |
| `xlsx.history.undo`                        | `{}`                                                                                  | Undoes the latest mounted Univer history entry; fails when none is available.                                                        |
| `xlsx.history.redo`                        | `{}`                                                                                  | Redoes the latest mounted Univer history entry; fails when none is available.                                                        |
| `xlsx.range.flash_fill`                    | `{ "sheet", "range" }`                                                                | Infers from target examples, preserves non-empty cells, and fills empty targets in one native write.                                 |
| `xlsx.range.text_to_columns`               | `{ "sheet", "range", "delimiter" }`                                                   | Splits one fully loaded text column using `tab`, `comma`, `semicolon`, or `space`; high-risk and undoable.                           |
| `xlsx.row.set_height`                      | `{ "sheet", "row", "count", "heightPoints" }`                                         | Sets a bounded 1-based row span to a final `0–409.5` point height through native undo.                                               |
| `xlsx.column.set_width`                    | `{ "sheet", "column", "count", "widthCharacters" }`                                   | Sets a bounded A1 column span and returns the actual quantized OOXML character width.                                                |
| `xlsx.column.copy_widths`                  | `{ "sourceSheet", "sourceColumn", "destinationSheet", "destinationColumn", "count" }` | Copies a bounded width vector through one native Undo unit without changing cell contents.                                           |
| `xlsx.sheet.set_freeze`                    | `{ "sheet", "frozenRows", "frozenColumns" }`                                          | Sets explicit frozen row/column counts; `0,0` unfreezes and native undo owns the change.                                             |
| `xlsx.sheet.set_gridlines`                 | `{ "sheet", "visible" }`                                                              | Sets final worksheet gridline visibility through native undo and the saved sheet-view journal.                                       |
| `xlsx.sheet.set_formula_view`              | `{ "sheet", "enabled" }`                                                              | Sets final per-sheet formula view through renderer-owned undo and the saved sheet-view journal.                                      |
| `xlsx.sheet.set_fit_to_pages`              | `{ "sheet", "widthPages", "heightPages" }`                                            | Sets explicit `0–1000` fit axes as one undo unit; `0,0` disables fit-to-page.                                                        |
| `xlsx.sheet.set_page_orientation`          | `{ "sheet", "orientation" }`                                                          | Sets `portrait` or `landscape` through exact renderer-owned undo and the saved page-setup journal.                                   |
| `xlsx.sheet.set_page_margins`              | `{ "sheet", "margins" }`                                                              | Sets `normal`, `wide`, or `narrow` through exact renderer-owned undo and saved OOXML margins.                                        |
| `xlsx.sheet.set_paper_size`                | `{ "sheet", "paperSize" }`                                                            | Sets one of seven visible paper-size codes through exact renderer-owned undo and saved OOXML page setup.                             |
| `xlsx.sheet.set_print_area`                | `{ "sheet", "range" }`                                                                | Sets a normalized explicit A1 print area or clears it with `null`; exact undo and saved defined-name state.                          |
| `xlsx.sheet.set_print_gridlines`           | `{ "sheet", "enabled" }`                                                              | Sets final printed-gridline state through exact renderer-owned undo and saved OOXML print options.                                   |
| `xlsx.sheet.set_print_headings`            | `{ "sheet", "enabled" }`                                                              | Sets final printed row/column-heading state through renderer-owned undo and saved OOXML print options.                               |
| `xlsx.sheet.set_print_scale`               | `{ "sheet", "scalePercent" }`                                                         | Sets a fixed integer print scale from 10 through 400 and disables fit-to-page in the same undo unit.                                 |
| `xlsx.sheet.set_print_titles`              | `{ "sheet", "rows" }`                                                                 | Sets an ascending explicit row span of at most 21 rows or clears it with `null`; exact undo and saved `_xlnm.Print_Titles` state.    |
| `xlsx.range.set_protection`                | `{ "sheet", "range", "protection", "fields" }`                                        | Records explicit locked/hidden OOXML flags for at most 10,000 cells; file-side and non-undoable.                                     |
| `xlsx.range.set_checkbox`                  | `{ "sheet", "range", "enabled" }`                                                     | Sets or removes checkbox validation over at most 10,000 cells through native Undo and browser save/reopen.                           |
| `xlsx.range.set_list_validation`           | `{ "sheet", "range", "values", "allowBlank", "showDropdown" }`                        | Sets a bounded inline-list rule through native validation history and declarative save.                                              |
| `xlsx.range.set_list_reference_validation` | `{ "sheet", "range", "sourceSheet", "sourceRange", "allowBlank", "showDropdown" }`    | Sets a bounded single-axis range-backed list through native validation history.                                                      |
| `xlsx.range.remove_data_validation`        | `{ "sheet", "range" }`                                                                | Removes any validation rule from an explicit bounded range through the same shared route.                                            |
| `xlsx.range.set_comparison_validation`     | `{ "sheet", "range", "kind", "operator", "operand1", "operand2"?, "allowBlank" }`     | Sets one of five scalar comparison kinds and eight operators through native validation history.                                      |
| `xlsx.range.set_custom_formula_validation` | `{ "sheet", "range", "formula", "allowBlank" }`                                       | Sets a bounded equals-prefixed custom formula through native validation history.                                                     |
| `xlsx.range.set_validation_messages`       | `{ "sheet", "range", nullable prompt/error fields }`                                  | Sets or clears bounded prompt/error metadata on one existing rule through native update-options Undo.                                |
| `xlsx.hyperlink.set`                       | `{ "sheet", "address", "target" }`                                                    | Normalizes and records one URL or internal-sheet link plus the retained link appearance.                                             |
| `xlsx.hyperlink.remove`                    | `{ "sheet", "address" }`                                                              | Removes one hyperlink target and clears its link appearance.                                                                         |
| `xlsx.table.list_styles` | `{ source?, offset?, limit? }` | Lists workbook-defined and built-in table style names. The default page size is 50 and the maximum is 100. |
| `xlsx.table.add` | `{ "sheet", "range", "style" }` | Applies a listed style to a new table, returns its generated name and groups normalized headers with table creation in workbook Undo. |
| `xlsx.table.set_style` | `{ "sheet", "table", "style" }` | Applies a listed style to a named table, including a newly created one, through workbook Undo and native save. |
| `xlsx.row.insert`                          | `{ "sheet": string, "row": integer, "count": integer }`                               | Inserts rows through the mounted Univer worksheet and undo journal.                                                                  |
| `xlsx.row.delete`                          | `{ "sheet": string, "row": integer, "count": integer }`                               | Deletes rows through the mounted Univer worksheet and undo journal.                                                                  |
| `xlsx.column.insert`                       | `{ "sheet": string, "column": string, "count": integer }`                             | Inserts columns before the named A1 column label.                                                                                    |
| `xlsx.column.delete`                       | `{ "sheet": string, "column": string, "count": integer }`                             | Deletes columns starting at the named A1 column label.                                                                               |
| `xlsx.sheet.add`                           | `{ "name": string }`                                                                  | Adds a worksheet through the mounted Univer workbook.                                                                                |
| `xlsx.sheet.rename`                        | `{ "sheet": string, "name": string }`                                                 | Renames a worksheet through the mounted state.                                                                                       |
| `xlsx.sheet.delete`                        | `{ "sheet": string }`                                                                 | Deletes a worksheet while retaining at least one sheet.                                                                              |
| `xlsx.sheet.move`                          | `{ "sheet": string, "position": integer }`                                            | Moves a worksheet to a 1-based tab position.                                                                                         |
| `xlsx.sheet.set_protection`                | `{ "sheet": string, "protected": boolean }`                                           | Records an explicit passwordless worksheet-protection state.                                                                         |
| `xlsx.sparkline.add`                       | `{ "sheet", "sourceRange", "targetRange", "type" }`                                   | Adds at most 200 row-aligned line/column/win-loss sparklines through shared Undo and native x14 save/reopen.                         |
| `xlsx.outline.set_level`                   | `{ "sheet", "axis", "start", "count", "level" }`                                      | Sets an absolute `0..7` row/column outline level through shared Undo and structural save/reopen.                                     |
| `xlsx.outline.set_detail_visibility`       | `{ "sheet", "axis", "start", "count", "hidden" }`                                     | Sets final detail visibility and the following summary item's collapsed state as one undo unit.                                      |
| `xlsx.defined_name.set`                    | `{ "name", "formula", "scopeSheet"?, "previousName"? }`                               | Upserts or atomically renames one workbook- or named-sheet-scoped Defined Name through native history.                               |
| `xlsx.defined_name.remove`                 | `{ "name", "scopeSheet"? }`                                                           | Removes one explicitly scoped Defined Name through the same native model and declarative save route.                                 |
| `xlsx.defined_name.create_from_selection`  | `{ "sheet", "range", "labels": "top" / "left" }`                                      | Creates workbook-scoped names from top-row or left-column labels, skipping invalid or duplicate labels as one native-history action. |
| `xlsx.workbook.merge_staged` internal      | `{ blobId, name, size, data }`                                                        | Appends all worksheets from one host-hydrated `.xlsx` source through native worksheet/history and save-journal paths.                |
| `xlsx.document.load_staged` internal       | `{ blobId, name, size, data }`                                                        | Loads host-hydrated `.xlsx` bytes through the retained workbook-open path without a recovery checkpoint.                             |
| `xlsx.document.save`                       | `{}`                                                                                  | Saves a workbook copy through the source-preserving worksheet patcher.                                                               |

The 120 public fully qualified XLSX operations and three internal staged operations are generated
registry operations. R6-09 retires all twenty-two public-era XLSX aliases; `open_local_file`
remains only as the internal staged-load transport alias. Save success returns
`{ "saved": true, "fileName": string }`; cancellation or write failure returns `execution_failed`.
Staged load success returns `{ "opened": true, "fileName": string }`; malformed descriptors and
load failure do not advance revision. The former open-ended Agent `ribbon_command` route was
removed in R2-110. Text-style changes must use `xlsx.range.set_text_style`. Alignment,
font appearance, fill, border, cell-style, number-format, merge, clear, fill, basic/custom sort,
remove-duplicates, AutoFilter toggle/clear/advanced criteria, aggregate-formula, Flash Fill, hyperlink, format-as-table,
cell-protection, sheet-protection, fixed print-scale, print-area, and print-title families must
use their exact operations above. Context-relative sheet/row/column insert/delete strings must use
the exact structure operations above. Agent `undo` and `redo` Ribbon strings must use
`xlsx.history.undo` and `xlsx.history.redo`; visible controls continue to use that same mounted
Univer history. Agent `paste-special:value`, `paste-special:formula`, `paste-special:format`,
`paste-special:col-width`, and `paste-special:besides-border` must use
`xlsx.range.copy_values`, `xlsx.range.copy_formulas`, `xlsx.range.copy_formats`,
`xlsx.column.copy_widths`, and `xlsx.range.copy_without_borders`; the visible Ribbon commands
continue to use Univer's native clipboard. Relative decimal Ribbon gestures
are represented to Agents as an explicit final number-format assignment. Sort keys use absolute A1
column labels inside the target range; deduplication requires fully loaded sheet data.
Hyperlink and protection operations share the same file-side journals as the visible Ribbon;
`xlsx.table.add` shares its table engine. R2-78 through R2-81 connect hyperlink, table, and
protection journals to the browser package writer and reopen path. Native table metadata and
worksheet protection state are hydrated again on open; passworded unprotect remains fail-closed.
Agent `copy`, `cut`, and `paste` are likewise UI-only because their result depends on transient
clipboard and selection state; deterministic calls use explicit source/destination operations.
`format-painter` is UI-only because it depends on the next user selection. The former unqualified
Agent Ribbon route is absent.

R2-102 and R2-103 add comparison plus text/blank/duplicate Conditional Formatting create/update
and exact-ID removal. XLSX context publishes at most 100 session rule IDs with sheet/range/kind
metadata; operations remain independent of the selected cell. They use Univer's native CF history
and declarative desktop/browser package save path. Interactive `cf-open` is not accepted from the
Agent.

Context includes workbook, active worksheet, active range/cell, visible value/formula, worksheet names, and bounded dimensions.

### PPTX

| Family     | Public operations                                                                                        |
| ---------- | -------------------------------------------------------------------------------------------------------- |
| Document   | `pptx.document.create_blank`, `pptx.document.save`, `pptx.document.save_as`                              |
| History    | `pptx.history.undo`, `pptx.history.redo`                                                                 |
| Selection  | `pptx.selection.set`                                                                                     |
| Slides     | `pptx.slide.add_blank`, `pptx.slide.duplicate`, `pptx.slide.delete`, `pptx.slide.move`                   |
| Objects    | `pptx.object.delete`, `pptx.object.set_transform`, `pptx.object.move_selection`                          |
| Text       | `pptx.text.set_paragraphs`, `pptx.text.set_font`, `pptx.text.replace_all`, `pptx.text.replace_selection` |
| Paragraphs | `pptx.paragraph.set_format`                                                                              |

Internal `pptx.document.load_staged { blobId, name, size, data }` is the nineteenth descriptor and
is rejected by direct `office_execute`. Inputs use exact bounded schemas; geometry uses
document-native EMU. R6-09 retires the legacy `save`, `select_objects`,
`replace_selected_text`, and `move_selected_objects` aliases; `open_local_file` remains only as the
internal staged-load transport alias. User and
Agent routes share the mounted `BrowserPresentation`, renderer refresh, dirty state, recovery,
native undo/redo, and persistence authority. Discovery advertises the 18 public descriptors only.

Context includes active slide, selected object summaries, bounding boxes, text, notes, and slide count.

### PDF

The retained PDF community renderer accepts local files from the visible browser picker and
`office_open_local_file`. Its PDF-owned Registry contains 32 operations: 29 Agent-visible and three
internal staged-byte routes.

| Family                  | Public operations                                                                                         |
| ----------------------- | --------------------------------------------------------------------------------------------------------- |
| Document                | `pdf.document.create_blank`, `pdf.document.set_metadata`, `pdf.document.save`                             |
| History                 | `pdf.history.undo`, `pdf.history.redo`                                                                    |
| Markup/pending          | `pdf.markup.add`, `pdf.note.update_saved`, `pdf.annotation.delete_saved`, `pdf.pending.delete`            |
| Drawing/signature       | `pdf.drawing.add`, `pdf.drawing.update`                                                                   |
| Text                    | `pdf.text.insert`, `pdf.text.replace`, `pdf.text.update_inserted`                                         |
| Image/static form       | `pdf.image.insert`, `pdf.image.transform`, `pdf.image.replace`, `pdf.image.delete`, `pdf.static_form.set` |
| AcroForm                | `pdf.form.set_value`                                                                                      |
| Watermark/header/footer | `pdf.stamp.set`                                                                                           |
| Pages                   | `pdf.page.insert`, `pdf.page.insert_blank`, `pdf.page.delete`, `pdf.page.replace`, `pdf.page.crop`, `pdf.page.reorder`, `pdf.page.set_size`, `pdf.page.set_rotation` |

Internal `pdf.document.load_staged { blobId, name, size, data }`,
`pdf.page.insert_staged { blobId, name, size, data, afterPageIndex }`, and
`pdf.page.replace_staged { blobId, name, size, data, pages }` receive Broker-hydrated bytes and
cannot be called through `office_execute`. Public page insertion and replacement accept bounded
absolute local PDF paths and stage their bytes. Insert, replace, blank insertion, crop, and paper-size
changes persist and reload the active document through one bounded browser-host byte history;
`pdf.history.undo` and `pdf.history.redo` use that history when no newer mounted App edit exists.
Other mutations use mounted App history or their declared persistence semantics. Blank-document
creation requires `confirmReplace: true` when it would replace an active document.
Staged document load resolves only after PDF.js parsing, page-size/base-rotation state, React
status, and the refreshed community command controller have committed for two animation frames.
A positive load acknowledgement therefore makes an immediately following typed mutation safe; it
cannot race the previous document controller.

R6-09 retires the legacy `delete_saved_annotation`, `undo`, and `save` aliases; `open_local_file`
remains only as the internal staged-load transport alias. Browser PDFium supplies searchable text
and content-image save paths; allowlisted script fonts are loaded lazily and cmap validation rejects
unsupported glyphs before mutation. Text replacement can move an exact run, retain neighbours around
a fragment, delete multiple matched objects, and emit selection-level font/size/bold/italic/color
runs. Threaded note replies preserve PDF `/IRT` and `/RT` identity. Save success returns
`{ "saved": true }`. Encrypted PDFs open read-only after password retry because browser save cannot
preserve the encryption envelope. Split, merge, N-up, per-page split, extraction, image export, Save
As, and print are separate-output host effects. The earlier R6-01 evidence is historical after this
source-current migration; the release gate remains fail-closed.

## Errors

All tool failures set `isError: true` and return `{ ok: false, error, message }` as structured content.

| Code                       | Meaning                                                                    | Recovery                                                                                    |
| -------------------------- | -------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------- |
| `session_not_found`        | No live Session or exact recovery exists for the requested id.             | Use the recorded id with `resume: exact`; use `latest` only for explicit disaster recovery. |
| `editor_offline`           | No mounted renderer is connected.                                          | Show/reopen the editor and wait for `connected: true`.                                      |
| `editor_view_conflict`     | Another mounted view owns this Session's active lease.                     | Continue in the existing editor; do not mount or bind a duplicate view.                     |
| `document_restore_failed`  | The exact saved source cannot be read or loaded.                           | Restore/reopen the original file; never substitute another Session's document.              |
| `revision_conflict`        | A new request's base revision or a chunk offset is stale.                  | Refresh context and rebuild a new intended mutation; exact known replays are exempt.        |
| `command_in_flight`        | Another mutation is pending or active.                                     | Wait for its result; replay only the exact accepted request when its outcome is uncertain.  |
| `command_not_found`        | A command, staged file, or recovery upload does not belong to the session. | Refresh/restart the affected workflow.                                                      |
| `command_timeout`          | This caller saw no acknowledgement within 15 seconds.                      | Keep the editor open; retry the exact same transaction request id and payload.              |
| `request_reused`           | A session request id was reused with a different transaction payload.      | Stop; use a new request id only for a newly grounded intended mutation.                     |
| `transaction_not_atomic`   | The requested group has no declared native atomic/undo route.              | Submit one operation; do not approximate a grouped transaction client-side.                 |
| `operation_not_found`      | The id is not an exact canonical Agent operation for the session format.   | Rediscover the canonical id; aliases and internal ids are not accepted.                     |
| `operation_schema_invalid` | Arguments do not match the operation's exact generated schema.             | Fetch detail discovery and correct the arguments without changing revision.                 |
| `operation_unavailable`    | Required live context, currently selection, is unavailable.                | Refresh context and establish the required live selection.                                  |
| `unsupported_operation`    | The format adapter does not implement the operation.                       | Read capabilities and choose a supported operation.                                         |
| `invalid_arguments`        | Tool or renderer arguments are invalid for the operation/format.           | Correct arguments without changing revision.                                                |
| `execution_failed`         | The mounted renderer rejected or failed the operation.                     | Preserve the message and current document state.                                            |
| `internal_error`           | An unexpected server error escaped the typed layer.                        | Inspect local server diagnostics.                                                           |

## Current limitations

These are current protocol or release limitations. They are not unexplained format-local retained
command gaps.

- Live revision, request journal, selection, and undo history remain process-memory/native-runtime
  state; broker restart is a new command epoch. Re-read context after restore; never replay a
  pre-restart mutation without checking its outcome. Exact bindings and opaque checkpoints persist,
  but cold restoration does not preserve native undo history or every last uncheckpointed keystroke.
- Recovery is local plaintext crash protection; encryption at rest and a user-facing recovery
  candidate browser are not implemented.
- DOCX and Markdown retained-command producer mappings are complete and both are included in the
  passing R6-01 release evidence.
- Standalone-browser overwrite depends on a granted `FileSystemFileHandle`; cancelling the picker is
  not a save. Inside an MCP Apps iframe, all five formats use the lease-checked internal atomic
  persistence protocol, not `ui/download-file`. Save As writes a collision-safe file under the
  configured output root; there is no arbitrary-path picker in the embedded protocol.
- XLSX mounts the community `App` directly; permitted renderer files and focused tests are retained, and 124 format-owned operations cover the audited mutation surface plus explicit calculation mode, recalculation, Goal Seek, native workbook themes, workbook structure protection, allow-edit ranges, manual page breaks, selection-derived Defined Names, and staged workbook merging through shared Univer/file-journal and browser save/reopen routes. A newly created session receives a renderer-owned OOXML package behind the first-commit command barrier, including registered stylesheet and Office theme parts; exact recovery repairs older blank packages that lack them. Worksheet lifecycle changes are serialized before mutations targeting newly added sheets. Native Error Checking and the 20-cell Watch Window remain renderer-owned read-only inspection/navigation. The 2026-09-08 source-current five-format gate records `ready: true`; later source drift remains fail closed.
- PPTX's 84-operation Registry covers every retained state-changing producer through its complete
  browser API, native history, recovery, and package save seam. The source-current native migration
  adds complete background gradients/images/reset/master-graphics visibility, object effects and
  geometry/adjustment handles, text-body direction/autofit/wrap/insets, expanded gradients/strokes,
  RTL paragraphs/tables, and 3D chart kinds. The 2026-09-08 source-current five-format gate records
  `ready: true`; later source drift remains fail closed.
- PDF exposes 46 public operations and four internal staged-byte routes. Browser PDFium writes
  native text and image content, including Bates numbering. PDF-lib preserves attachments, measured
  lines, AcroForm fields, comments, drawings, stamps, metadata and pages. Immediate page writes
  share the mounted whole-document Undo/Redo journal. The September release approval covers its
  recorded source snapshot.
- All five generated editor mounts have standalone visual smoke coverage and active four-state
  Codex-host pixel matrices. R6-01 adds pinned-source split-view provenance, deterministic
  small/medium/large opens, cold start, interaction, ACK decomposition, and peak-memory evidence.
- Background or UI-closed editing remains prohibited.

## December 2026 format operations

- DOCX comparison accepts optional `exportRedline: true` in the existing `docx.document.compare`
  operation. The mounted document is the original. The staged local file is the revised version.
  The renderer serializes current content, produces tracked changes and uses `export-copy`.
  The result contains `redlinePath`. Both input files and the active Save binding are preserved.
  The summary uses the same current unsaved document as export. Picking the comparison input
  does not register a writable handle. A conflicting file created during an export is preserved;
  the next export chooses an available name. Ordinary rectangular tables with explicit grid
  widths support row and column changes in the same comparison, including wording changes
  in retained cells. The renderer identifies retained columns by width, cell content and
  order. A whole-column decision adjusts the surviving grid and its widths.
  Body tables with an unchanged horizontal or vertical merge expose cell wording revisions.
  Nested body tables expose wording and entire-row revisions in the same review operation.
  Saving a single decision preserves the remaining native records and untouched cell XML.
  Matching header/footer variants support text, whole paragraphs, complete fields and
  embedded pictures. A field can contain nested instructions or span several paragraphs.
  Reviewing a complete field keeps its boundaries and cached display together.
  The pane identifies the section and variant and previews changed pictures.
  Creating or removing a section’s explicit header/footer reference counts as a change even
  when the inherited content looks identical. The independent DOCX carries native content
  revisions and a supplementary pending link record. The mounted decision and Undo paths
  preserve the section relationships. Save materializes the chosen link using ordinary
  Word section references. LibreOfficeDev drops the supplementary record if it resaves
  a still-pending copy. [Interoperability verification](../migration/upstream-2026-12-docx.md#节引用与续前节)
  Header/footer tables expose cell wording and inserted or deleted rows in the same
  comparison and review operations. Nested cell wording retains the containing grid.
  A whole column in an ordinary header/footer table has one decision covering its cells
  and grid width. On an unchanged grid, body and header/footer tables can also represent
  merged or split cell layouts with native tracked rows. A vertically merged group
  under the same revision author and date receives one decision for its connected rows.
  Shared parts have one set of review decisions in the mounted document history.
  When a review copy is open, `docx.revision.apply_decision` applies to the selected scope,
  including its paragraph boundaries. The existing Undo/Redo commands restore decisions before Save.
  The public and staged comparison operations accept `granularity` (`word` by default or
  `char`), `ignore` (an array containing `case` or `whitespace`), `compareNotes` and
  `detectMoves` (both default to true). The Review ribbon supplies the same settings.
  The summary includes `moved`. A moved body paragraph or an unambiguous passage of four
  or more words has one source and one destination. A current review decision resolves both
  ends together. A change inside a matched footnote or endnote uses the same review history.
  Note numbers in the comparison pane follow the references in the body.
- `pptx.chart.add` and `pptx.chart.update` write chart caches and an embedded Excel
  workbook from the same data on the existing native history path. A title-only update preserves
  the original workbook and references. A data edit protects cells outside the chart range.
  Each entry in `series[].values` may be a number or `null` for a blank chart point.
  Existing series can reference multiple worksheet areas, scoped names, native table columns
  and local OFFSET, INDEX or A1-style INDIRECT sources. Use the current point count for table and
  dynamic references. Edits that change their own target address, change table headers or totals,
  or overwrite a calculated table column fail before history advances.
  [Supported inputs and package checks](../migration/upstream-2026-12-pptx.md#内嵌表格与动态图表引用)
  Edits use workbook point order even when the slide plots sorted dates. Direct ranges with a
  known final direction can extend into free cells. [Chart reference behavior](../migration/upstream-2026-12-pptx.md#多区域及命名图表数据)
  The slide-size command accepts
  1–56 inches per dimension, shared with the portrait/landscape, A3/A4 and custom-size controls.
  `pptx.document.open_print_dialog` opens the same user-confirmed handout selector with optional
  layout and page order.
- Use `pptx.animation.list` with `slideIndex` to read the animation pane in playback order. Optional `offset` and `limit` page through the items. The default page size is 25 and the maximum is 100. Each item includes its zero-based `index`, `objectId`, effect and timing. A motion effect also includes `motionPath`. The result reports `total` and a nullable `nextOffset`.
- `pptx.animation.set_motion_path` takes `slideIndex`, `index`, `objectId` and `motionPath`. Its optional `expectedPath` must match the current path. Coordinates use fractions of slide width and height. M, L, C and Z, their relative forms, and a final E marker are supported. An unchanged path returns `changed: false` and leaves history intact. A successful edit is one native Undo. [Canvas and file verification](../migration/upstream-2026-12-pptx.md#运动路径手柄)
- `pptx.narration.get` takes a zero-based `slideIndex` and returns embedded recording IDs, PCM durations in milliseconds, `advanceMs`, `showNarration` and `useTimings`. An absent advance time or unknown audio duration is `null`. `pptx.narration.set` takes `slides` with distinct `slideIndex` values, base64 16-bit PCM WAV `data` and optional `advanceMs` (defaults to the audio duration). A batch accepts up to 100 MiB of decoded audio and creates one native undo step. `pptx.narration.clear` takes `slideIndexes`, keeps timings and other media, and reports `changedSlides`. Microphone recording starts through the Slides UI with browser permission.
- `pptx.model3d.add_bytes` embeds a GLB 2.0 model and a picture preview. `pptx.model3d.get_rotation` takes `slideIndex` and `objectId` and returns `xDegrees`, `yDegrees` and `zDegrees`. `pptx.model3d.set_rotation` takes the same target and three angles. A changed view updates its rotation and preview in one native undo step. An unchanged view returns `changed: false`. An unreadable target or a failed preview leaves history intact. [GLB, older posters and save behavior](../migration/upstream-2026-12-pptx.md#原生-3d-模型与视图)
- `pptx.table.set_style` accepts a native `styleId` or a named `styleName` preset. Direct edits allow
  `firstRow`, `lastRow`, `firstColumn`, `lastColumn`, `bandedRows`, `bandedColumns` and `rtl`.
  The table Ribbon uses the same history and displays the imported style ID.
- `xlsx.pivot.add_chart` creates an Excel-recognizable PivotChart. `xlsx.pivot.set_slicer`
  controls the presence of a field's slicer. Member filters, Undo, Redo and Save operate on the
  same mounted workbook. Existing x15 timeline parts and their shared cache IDs survive saving.
  `xlsx.pivot.set_timeline` creates, filters or removes a native timeline on a worksheet PivotTable.
  Supply `pivotId`, `field` and `enabled`. Use `level` with `startPeriod` and `endPeriod` to select
  inclusive years (`2025`), quarters (`2025-Q2`), months (`2025-04`) or days (`2025-04-18`).
  An enabled timeline with only `level` changes how dates are displayed and retains its filter.
  Omitting the level, both bounds and report connections clears the filter. Existing `startMonth` and `endMonth`
  inputs continue to select inclusive whole months. The two forms of bounds are mutually exclusive.
  The Timeline panel and the operation share workbook Undo, save and x15 restoration.
  Both control operations accept optional `connectedPivotIds`, the complete list of distinct
  published PivotTable part IDs. A slicer connects worksheet reports sharing one native PivotCache.
  A timeline connects reports using the same worksheet source, including independent caches. Supply
  the control's field and any currently connected report as `pivotId` when updating it. A connections-only
  change preserves the current filter. Detaching a report leaves its last member selection in place.
  One Undo restores the preceding connections and each affected report's previous filter.
  The current worksheet context publishes report names and part IDs in `selection.pivots`.
  Its `selection.pivotControls` lists up to 32 controls. A saved external cube view on the active sheet
  or tied to one of its reports has `kind: "olap-slicer"` and `readOnly: true`. It reports the stored
  level, the source and cached member counts, and up to 16 cached members and 16 saved selections.
  Use `xlsx.pivot.read_olap_slicer` with its `slicerName` (the published `name`) for the full list.
  `list` accepts `members` (default) or `selections`. `offset` counts entries in that list starting at
  zero. `limit` defaults to 32 and accepts 1–100. The result gives the list's `count` and `nextOffset`,
  which is null on the last page. A member's native `index` can skip uncached positions. Reads use the
  mounted file metadata and leave workbook history and dirty state intact.
- DOCX `docx.paragraph.set_style` accepts `indentFirstLineChars` in hundredths of a character.
- `markdown.document.set_source` and `markdown.footnote.insert` use the mounted TipTap
  transaction/history path. The outline changes the selection. Open, save, recovery and export
  read the same document, preserving unchanged Markdown source. The optional `highlight` flag
  in `markdown.text.set_marks` toggles a native `==highlight==` span. The toolbar and
  `markdown.document.export_docx` export footnotes as native Word notes. Repeated
  references point at the first note. Ordinary hyperlinked runs write their targets into the Word note part’s relationships. Structured note bodies retain supported lists, quotes, tables, code, equations and pictures. Ambiguous, unused or unresolved labels remain readable.
- `pdf.document.open_print_dialog` accepts an optional `range` (all, current, or 1-based page
  ranges such as `1-3,5`). It opens the range selector. The user confirms in the renderer before
  the browser handles printing. Opening the selector makes no journal entry.
- `pdf.bookmark.add`, `pdf.bookmark.rename` and `pdf.bookmark.delete` edit the mounted outline.
  Changes share native Undo/Redo and Save. Existing named and external destinations survive.
- The existing `pdf.markup.add` operation accepts `squiggly` for a native wavy underline.

For `pdf.drawing.add` and `pdf.drawing.update`, a link drawing has `kind: "link"`, a zero-based source `pageIndex`, a positive-area PDF-space `rect` and exactly one destination. Use `url` for a web, mail or telephone link, or `destPage` for a one-based original document page. A GUI gesture translates the displayed destination into this page identity. Native Save writes the destination as a page reference so a reordered page keeps the link. The drawing ID used by Update follows the existing drawing operation contract.

Markdown's `markdown.text.set_marks` supports code spans combined with other inline marks. The existing selection, native Undo and source-save contract also applies to these combinations.

The PPTX resource requests the host's clipboard-write permission. The selection context menu and
`pptx.object.copy_as_image` copy the identified objects on one slide as a transparent PNG and
return its dimensions through MCP. Clipboard output leaves document history untouched.
`pptx.master.object.add` adds a text box, shape or connector to an identified slide master or
layout. It shares the master editor's undo and save path.

In Sheets, `xlsx.chart.set_series` accepts optional `plot` (`barChart`, `areaChart` or `lineChart`) and
`secondaryAxis` per series, matching the Select Data dialog. PivotTable values in
`xlsx.pivot.add` and `xlsx.pivot.update` accept `showAs`, with `baseField` and `baseItem`
for modes that require them. The operation manifest lists the supported values.

Large XLSX sessions read cell pages and shared strings when requested. Opening the visible sheet activates its bounded static formula dependencies. UI and `xlsx.range.set_values` edits to a precedent recalculate the visible result through the mounted workbook. `xlsx.history.undo`, `xlsx.history.redo` and `xlsx.document.save` use the same session and revision as other edits. The existing save payload also stores changed scalar results of activated formulas in native cached values. Opening and reading ranges do not create undo entries.

For an existing chart, `xlsx.chart.update` accepts a `series` array of up to 24 patches. Each patch identifies a different existing series by zero-based `index` and supplies `name`, `categories` (numeric X for XY plots), or `values` (Y). A supplied `categoriesRef` or `valuesRef` must accompany its vector. An omitted vector stays as it was. A supplied vector without a reference becomes literal data. The patch shares the chart editor’s native undo and save path. [Mixed-chart examples](../migration/upstream-2026-12-xlsx.md#混合图表的系列与坐标轴)

Use `xlsx.formula.list` with `sheet` and an optional `limit` (1–100, default 32). Each item has an A1 `address` and a `formula` beginning with `=`. Pass the last page's `nextAfter` as `after` to continue in row-major order. The last page returns `nextAfter: null`. Each call observes the current revision, including unsaved values, formulas and structural edits. Reading preserves selection, dirty state and native Undo. [Large workbook evidence](../migration/upstream-2026-12-xlsx.md#大工作簿的动态引用与公式清单)

Use `xlsx.comment.read` with a worksheet name and a single A1 address. An empty or ordinary-note cell returns `thread: null`. A thread reports its root ID, author, date, text and resolved state. Replies retain their own IDs, authors, dates and parent IDs. Pagination defaults to 20 replies and supports a `limit` of 1–50. Pass `nextOffset` back as `offset` for the next page.

`xlsx.comment.add` and `xlsx.comment.reply` take text and an optional local author display name. `xlsx.comment.edit` replaces the text of the given `messageId` in an open thread. `xlsx.comment.set_resolved` takes a `resolved` boolean. `xlsx.comment.remove` deletes the addressed discussion and activates its anchor. These commands share native history with cell edits and the Review pane. The existing `xlsx.note.set` and `xlsx.note.remove` operate on ordinary notes. [Save behavior](../migration/upstream-2026-12-xlsx.md#线程批注)

`xlsx.note.read_picture` reports the file name, image type and displayed dimensions in pixels for the ordinary note at `sheet` and `address`. It returns `picture: null` for a cell without a note image. `xlsx.note.set_picture` stages an absolute local PNG, JPEG or GIF path with the existing 20 MiB image limit. It can create a picture-only note or replace a note's image while retaining the caption. `xlsx.note.remove_picture` clears that fill. Both edits use native worksheet history. [Note picture round trip](../migration/upstream-2026-12-xlsx.md#普通备注中的图片)

`xlsx.cell.read_picture` returns the media type and available description of the rich-value picture in `sheet` and `address`, or a null `picture`. `xlsx.cell.set_picture` stages an absolute local PNG, JPEG or GIF path up to 20 MiB and replaces the cell value. `xlsx.cell.remove_picture` clears that value and retains the style. Both use the mounted worksheet's native undo. [In-cell picture persistence](../migration/upstream-2026-12-xlsx.md#单元格内图片)

The Home table gallery and both table mutations accept styles declared for tables in the open workbook and the 21 Light, 28 Medium and 11 Dark Excel styles. The read-only `xlsx.table.list_styles` query accepts an optional `source` of `workbook` or `builtin` and returns the name and source of each style with a nullable `nextOffset`. Workbook-defined style records and their differential formats are preserved when tables change style. [Table style verification](../migration/upstream-2026-12-xlsx.md#工作簿自定义表格样式)

The Sheets spelling family checks the mounted workbook with its offline en-US dictionary. `xlsx.spelling.check` accepts an optional sheet, offset, limit (1 to 100) and restart flag to clear single-cell dismissals. The result includes findings, total, checkedCells, nextOffset, loadedOnly, truncated, language and enabled. The scan covers up to 5,000 loaded cells containing checkable text. `xlsx.spelling.suggest` returns up to five corrections. `xlsx.spelling.replace` corrects the first exact word at a sheet and address. `xlsx.spelling.replace_all` applies the replacement across the checked cells, optionally scoped to one sheet, as one workbook Undo.

`xlsx.spelling.ignore` accepts a word and either cell scope with a sheet and address or workbook scope. `xlsx.spelling.learn` and `xlsx.spelling.set_enabled` return whether the browser persisted the preference. These settings affect proofing across workbooks. Dismissals and preferences use no document undo entries. [Spelling verification and limits](../migration/upstream-2026-12-xlsx.md#工作簿拼写检查)

Use the existing `xlsx.cell.set_formula` for GROUPBY, PIVOTBY, REGEXTEST, REGEXEXTRACT, REGEXREPLACE and PERCENTOF. Enter the visible Excel formula with its leading equals sign. GROUPBY and PIVOTBY accept a bare aggregate such as SUM. The browser writer encodes the storage function names when saving. [Formula options and evidence](../migration/upstream-2026-12-xlsx.md#分组聚合正则与占比公式)

### PPTX native equations

Use `office_execute` with `pptx.equation.list` to read a zero-based `slideIndex`. Optional `objectId`, `offset` and `limit` narrow the result. The default page size is 25 and the maximum is 100. Each item includes `objectId`, `paragraph`, `run`, `text` and `latex`. Direct grouped text members also include `groupId`. Table items include a zero-based `cell` object with `row` and `column`. A null `latex` indicates an equation the editor can preserve but cannot convert back to editable LaTeX.

`pptx.equation.insert` takes `slideIndex` and `latex`. An optional `target` with `objectId`, `paragraph` and a UTF-16 `offset` selects an insertion point. Pass the item's `groupId` or `cell` when applicable. Without a target the command creates a text box. `pptx.equation.update` takes `slideIndex`, the item's address, and a replacement `latex`. Passing `expectedLatex` checks the current equation before changing it. An unchanged result has `changed: false`. Each accepted change uses the mounted Slides history. [Native package and verification](../migration/upstream-2026-12-pptx.md#原生数学公式)

### Markdown source, outline and page exports

- `markdown.document.get_source { offset?, limit? }` returns `text`, `offset`, `totalLength` and `nextOffset`. It reads the same string as Save, including frontmatter, BOM and line endings. The default page is 8,192 UTF-16 code units and the maximum requested limit is 32,768. Offsets must lie on character boundaries. A single supplementary character may fill two units when the requested limit is one.
- `markdown.outline.list { offset?, limit? }` returns `items`, `total` and `nextOffset`. Each item has a heading `level`, sidebar `text` and a ProseMirror `pos` immediately before the heading. The default is 25 headings, with a maximum of 100. Both queries use zero-based offsets and return null for the last page. They read unsaved content and leave selection, native history and recovery untouched.
- `markdown.document.export_png {}` downloads one ZIP containing the current document as numbered A4 PNG pages at 192 DPI. It acknowledges `{ exported: true, fileName, pageCount }` after all pages have been encoded and the download initiated. The toolbar uses the same export. Failed rasterization returns `execution_failed` before the download starts.

### PDF embedded files

Use `pdf.attachment.list` with optional `offset`, `limit` and `includeRemoved`. Each result supplies the catalog key, filename, description, known byte size and pending state. `editable` reports whether the source accepts attachment edits. `pdf.attachment.add` takes an absolute local file path and optional description. The broker stages the bytes for the mounted PDF session. `pdf.attachment.remove`, `pdf.attachment.restore` and `pdf.attachment.export` take the exact catalog key in `name`. Export downloads the file under its embedded filename. Add, remove and restore participate in the document's native history and become permanent on PDF save.

### PDF measurements and Bates numbering

`pdf.measure.add` accepts a zero-based original `pageIndex` and two points, `from` and `to`, in PDF user space. Supply `calibration: { length, unit }` for the reference distance. The mounted editor accounts for the page's physical unit and returns the pending line's `id` and formatted `label`. `pdf.measure.update` takes that ID and new endpoints and keeps the line's original scale unless a replacement calibration is supplied. The session scale lasts until another document opens. Saved lines keep their endpoints and labelled appearance.

`pdf.document.apply_bates` numbers the current visible page order. Supply an optional `prefix`, `start`, `digits`, `fontSize`, RGB `color` in 0–1, and a `position` such as `bottom-right`. The inclusive `firstPage` and `lastPage` are one-based visible positions. Omitting the end uses the last visible page. The response returns `count`. All inserted labels share one undo step and save as searchable page text.

### PDF form design

`pdf.form.list_widgets` accepts an optional original zero-based `pageIndex`, `offset` and `limit` (32 by default, at most 100). It returns `widgets`, `total` and `nextOffset`. A widget has an `id` for the current mount, a field `name`, a page and rectangle in PDF user space. Date, choice, radio and signature widgets include their applicable type information. Refresh IDs after save or reopen.

- `pdf.form.add_field` accepts a page, rectangle, name and kind from `text`, `checkbox`, `radio`, `choice` or `signature`. Date fields use `text` with `dateFormat`. Each radio in a group has the same name and a distinct `exportValue`. New text, check and choice fields accept defaults. The result includes the pending widget ID.
- `pdf.form.update_field` takes an ID and `changes`. A widget created in the session can change its name and type-specific properties. A saved widget accepts `rect`, `readOnly` and `required`. The flags apply to its whole AcroForm field. `pdf.form.set_widget_rects` moves or resizes a group in one undo step. `pdf.form.remove_field` removes the specified widget, preserving the other members of a group.
- `pdf.form.set_value` addresses a field by name. The mounted editor validates choice members, read-only status and dates before recording a fill. Dates support `yyyy-mm-dd`, `mm/dd/yyyy`, `dd/mm/yyyy` and `yyyy/mm/dd`. Encrypted documents, XFA forms and completed signatures are protected from field design. [PDF migration details](../migration/upstream-2026-12-pdf.md#交互表单设计)

## Migration-start snapshot operations

Use `office_execute` on the open document and page discovery results through the normal operation catalog. Word comparison writes an independent redline and accepts `compareFields`, `compareTextBoxes` and `compareComments`. Use `docx.revision.list` before `docx.revision.apply_decision` with `scope: "index"`. Re-read the list after a decision or undo.

| Format | Operations and addressing |
| --- | --- |
| XLSX | `xlsx.table.set_design` addresses a table by worksheet and name. `xlsx.calculation.data_table` takes a rectangular `tableRange` and one or both input cells in the active sheet. Its outputs are static sampled values. |
| PPTX | `pptx.smartart.inspect` and `pptx.smartart.edit` take a slide index and live object ID. Use inspected zero-based node paths for structural edits. |
| Markdown | `markdown.block.copy_link` returns the current block link and writes its marker when necessary. `markdown.view.set_theme` changes a local paper preference. |
| PDF | `pdf.form.list_widgets` supplies live widget IDs for `pdf.form.arrange_fields` and `pdf.form.duplicate_fields`. `pdf.form.detect_fields` takes an optional zero-based original page index and returns the newly created widget IDs. |
