# Migration ledger

## 2026-12-02 Antigravity dual-host support and strict-CSP packaging

TandemFolio now ships dual host shells over the shared broker and five retained renderers per [ADR 0018](../adr/0018-antigravity-host-and-dual-packaging.md):

- **Host shell separation**: `hosts/antigravity/` provides native `plugin.json`, `mcp_config.json` (`tf` server key, `eager: true` on the 11 public tools, `TANDEMFOLIO_HOST_PROFILE=antigravity`, and plugin-local `TANDEMFOLIO_STATE_DIR`), vector icon, and Skill wording; `plugins/tandemfolio/` remains Codex-dedicated.
- **Strict-CSP & `blob:` sandbox resilience**: `packages/host-bridge` introduces `safe-storage.ts` (safe browser storage fallback only when `localStorage` throws/is unavailable) and `tool-call-limiter.ts` (4 concurrent `callServerTool` cap with a reserved poll slot), fixes inline `displayMode` when `availableDisplayModes` is omitted, and applies host theme/CSS variables. Across the five renderers, remaining bare `localStorage` calls migrate to `safe-storage`; Markdown's KaTeX print CSS switches to `?raw` instead of `?inline` `new URL(..., import.meta.url)`; PDF statically assigns `globalThis.pdfjsWorker` (eliminating `blob:`/`data:` worker CSP failures and shrinking the Codex PDF bundle below 6.34 MB) and falls back from `new URL('pdfjs/', document.baseURI)` to `./pdfjs/`.
- **Packaging, distribution & safe default output**: `tools/lib/inline-module-vault.mjs` and `tools/package-antigravity-plugin.mjs` bundle all five Antigravity editors within 10 MB and zero `script-src blob:` dependencies (`tests/inline-module-vault.test.mjs` verifies all five inside `blob:` + `sandbox="allow-scripts"` + strict CSP). `tools/package-distribution.mjs`, `distribution/verify.mjs`, and `distribution/install.{sh,ps1}` optionally include and verify `antigravity/tandemfolio/` and accept `--target=codex|antigravity|all` while preserving `codex` as default. `DocumentSaveStore` detects occupied default `~/Documents/TandemFolio` checkouts/bundles and automatically routes new document saves to `~/Documents/TandemFolio-Documents`.
- **Verification status**: Live Antigravity Side Pane checks passed end-to-end across all five formats (DOCX, XLSX, PPTX, Markdown, PDF), and unit/distribution/Antigravity CSP checks pass. The community upstream pin is unchanged and source-current release evidence remains fail-closed until recaptured and approved.

## 2026-10-26 beta.4 CI repair

XLSX Save now publishes its pending native reopen through the same readiness fence
as Open, including cell loading and history installation. Agent edits wait until
the replacement workbook is ready; no alternate state or undo authority is introduced.
The deterministic browser regression delays save completion and the reopen data read.
The existing bounded renderer-commit wait prevents hidden-frame suspension from stranding reopen.
PPTX painted-width regression avoids fractional-size system-font hinting while
retaining exact bold full-width advances and fractional-size metric coverage.
The failed beta.4 tag workflow is retained as evidence; publication requires fresh
source-current capture and a successful replacement tag workflow.

## 2026-10-24 repaired plugin release validation

Final package checking rejected the security-patched directly inlined PPTX resource at 4,005,437
bytes against its unchanged 4,000,000-byte ceiling. The existing embedded gzip module vault now
carries the complete PPTX single entry in 1,615,904 bytes. Package tests decode the entry to
inspect retained/prohibited source and verify its dependency graph; mounted-host tests retain
the same document, history, and save routes. No capability, budget, baseline, or source pin is
removed or weakened to satisfy the ceiling.

The PPTX repair is validated against a newly approved source-current five-format capture.
XLSX bootstrap p95 is 401.8 ms against the unchanged 500 ms ceiling, all split-view comparisons
are below 3%, and the release gate generates `ready: true`. A rejected diagnostic XLSX startup
outlier is retained locally and was not approved. Production dependency patches stay within
compatible ranges and reduce the live production audit from nine vulnerable packages to zero.
The final editor/server bundles and local plugin cache suffix are regenerated; the upstream pin,
mounted-authority contract, persistence targets, and public operation semantics are unchanged.

## 2026-10-24 PPTX image preview and bold CJK spacing repair

PPTX browser rendering omitted the native builder's media resolver. Picture objects and embedded
media survived package save but appeared as placeholder rectangles in the live canvas and
thumbnails; background image fills and master previews had the same missing boundary. The owned
browser presentation adapter now resolves image references against its current native archive for
every slide/master render, retaining native geometry, crop/effects, history, and serialized bytes.
Byte-keyed weak caching avoids stale images after replacement or undo/reopen without creating
another document model. Standard image MIME types and the retained SVG/metafile loading routes
are passed to the existing loader; missing package parts remain unresolved.

Three native browser integration regressions cover replacement/undo/redo, background fills, and
master inheritance/refresh. A packaged-host pixel regression covers Agent image insertion,
stage/thumbnail paint, Save and file reopen with one iframe mount. Manual verification of the
reported five-slide file restores all six image objects.

The retained render package's heuristic metrics previously enlarged bold CJK advances by four
percent, inserting excess title spacing and causing premature wrapping. Full-width clusters now
retain their one-em advance; proportional Latin estimation and exact OpenType measurement are
unchanged. Two metric regressions and an actual browser glyph-measurement comparison cover the
reported title pattern. This does not claim WPS-identical font metrics or rewrite the presentation's
content. Source drift invalidates prior release evidence.

## 2026-09-08 XLSX on-demand media and command UI

The blank XLSX entry previously linked the EMF/WMF converter even though it is needed only after a
workbook media part with a metafile MIME type is rendered. `WorkbookVisuals` now recognizes the same
metafile MIME family locally and imports the existing DOCX-engine converter on demand. The mounted
Univer workbook, media read path, preview output, and document authority are unchanged; the complete
converter remains embedded in the self-contained plugin resource. A package-level RED/GREEN
regression requires the converter to be absent from the blank-editor entry and present in a deferred
module. Seven fresh Chromium starts record XLSX bootstrap p95 at 429.8 ms under the unchanged 500 ms
ceiling.

The same blank-entry boundary now defers command-only dialogs in `ExcelShell` and `App`, including
formatting, pivot, formula, page-layout, advanced-filter, chart, equation, screenshot, symbol, and
icon surfaces. The symbol value helper moved into a UI-independent module so Agent and user symbol
insertion still converge on the same cell mutation without statically linking the dialog. Every
dialog remains embedded in the self-contained module graph and loads only when its existing state
becomes active. Package tests require the named deferred modules; mounted browser regressions cover
image media, symbol, advanced filter, Name Manager, Insert Function, and Header & Footer flows.

## 2026-09-10 XLSX Name Box selection-order repair

The retained Name Box and Go To dialog now await Univer's asynchronous active-cell edit commit
before changing the workbook selection. The former fire-and-forget commit could complete after the
jump and restore the previous cell, leaving the host snapshot at `A1` even though the user entered a
different range. A focused ordering test and repeated no-retry print-area Ribbon scenario cover the
same mounted selection, undo, and saved OOXML path.

## 2026-09-08 XLSX copy-value and release visual repair

The retained Save As quick-access control shifted the positional QA-button indexes used by the
XLSX release tracer, so copy-operation scenarios invoked Save As instead of Undo and Undo instead
of Redo. The tracer now addresses Save, Undo, and Redo by their accessible command names. During
that repair, a source formula whose mounted engine value had not settled exposed a real
`xlsx.range.copy_values` gap: the operation now falls back to the file-backed cached formula value
only when the live scalar is null and the source cell is a formula. The write still uses one
mounted Univer destination mutation and the same native Undo/Redo and save path. The release
tracer also waits for the opened workbook before Name Box navigation and asserts column widths
against the active workbook's measured normal-font MDW.

## 2026-09-08 blank XLSX stylesheet/theme save repair

Task `01a07e95-a365-7e30-bc21-1e0916b5aacb` completed 123 mounted XLSX mutations, including six
worksheets, validation, conditional formatting, notes, named styles, number formats, and two native
charts. Save then failed with `The workbook stylesheet is missing; formatting cannot be saved`, and
the follow-up theme mutation confirmed that the package also lacked an editable theme part. R6-20
adds both standard parts, their workbook relationships, and content-type declarations to new blank
and CSV-backed packages. The browser adapter repairs pre-R6-20 blank packages on exact recovery, so
the existing renderer/file-journal path can persist the full workbook without a template or a
second document authority. A test first reproduced the exact missing-stylesheet error; another
packaged-browser regression verifies style, currency number format, theme, chart, and save/reopen.

## 2026-09-07 blank XLSX chart/save repair

Replaying task `01a07b3b-0298-70f0-a060-cd12a870b503` showed that the Agent issued both native
chart operations, but the mounted blank workbook had no `LazyWorkbookState`; both charts returned
`Open a file-backed XLSX workbook first`, and `xlsx.document.save` returned `无法保存工作簿`. R6-19
uses the existing minimal XLSX package generator and browser package adapter to attach backing state
after the first committed canvas and before Agent mutation. Save now establishes added worksheet
identities before replaying cells, validation, conditional formatting, notes, and visuals scoped to
those sheets. The renderer remains mounted once and authoritative; no headless workbook or AI path
was added. The end-to-end regression creates an added dashboard sheet, writes chart data, inserts a
native line chart, saves the XLSX, and asserts `xl/charts/chart1.xml` exists.

## 2026-09-05–06 selective upstream synchronization

The extraction baseline remains `dc4d7e5927864498913b7ba42d0da06cc7cf628e`.
Reviewed candidate: `f2c3d0879df29622d5a447935d2b4aeac033544d`.
See [commit dispositions and integrated native capabilities](upstream-review-2026-09-05.md).
This synchronization now retains all applicable DOCX-, XLSX-, PPTX-, and PDF-native editing, layout,
rendering, and round-trip work from the reviewed candidate, plus the earlier cross-format fixes.
AI, enterprise, account, telemetry, Electron/IPC, OCR sidecar, and encryption-preserving write remain
excluded:

| Source commit                                                  | Modified/admitted community paths                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| -------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `945c370`                                                      | Modified `packages/docx-engine/src/parse.ts`; added `packages/docx-engine/tests/entity-decoding.test.ts`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| `3548a80`                                                      | Modified `apps/slides/src/renderer/App.tsx`, `SlideCanvas.tsx`, `TextEditOverlay.tsx`; added `apps/slides/src/renderer/table-hit.ts` and `apps/slides/tests/table-hit.test.ts` (extended for flips/bleed)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| `4846ace`                                                      | Modified `apps/slides/src/renderer/file-actions.ts`; added/adapted `apps/slides/tests/save-serialization.test.ts` for browser-host globals, Save As and rejected writes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| `bc1dceb`                                                      | Modified `apps/sheets/src/renderer/univer-sync.ts`; added `apps/sheets/tests/read-sheet-range-batching.test.ts`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| `567ad37`, `a5b5903`                                          | Adapted DOCX Ribbon/Ruler, icons and local i18n for per-side/inside table borders plus the complete Bar-tab cycle; extended the existing typed cell-border route and native Undo kernel; added focused border/ruler tests. |
| `41f87f3`, `449f03a`, `4d277b5`                               | Adapted XLSX Go To grid bounds, quoted trailing-newline TSV serialization, and consistent whole-cell replacement whitespace handling in both mounted and planned paths; added the upstream regression cases. |
| `ea13074`                                                      | Already covered by the retained Save/Save As serialization queue and its rejection-continuation test; no duplicate implementation was introduced. |
| PPTX snapshot lineage through `9f971ed`                        | Selectively admitted the candidate's browser-safe PPTX engine, render, editor, and localized UI work: ChartEx/3D charts, SmartArt hierarchy/fallback, scene 3D, WordArt/effects, preset/custom geometry and adjustment handles, complete fills/strokes/backgrounds, embedded fonts, warped/vertical/RTL text, rotated/flipped table interaction, picture effects/crop, relationship cleanup, print layouts, and source-current OOXML round-trip fixes. Added seven typed mutations through the existing mounted BrowserPresentation history/save seam. AI/Agent lifecycle, accounts, telemetry, Electron/IPC, desktop font downloads, generated-page assets, and enterprise sources remain excluded.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| XLSX formula-reliability snapshot lineage through `9f971ed`    | Retains the post-read structural-race guard for streamed formula closure and adapts the upstream formula-engine size gate to browser-open `Blob` bytes. Oversized workbooks and truncated formula indexes keep cached values without starting the fallback engine; AI planning guards and desktop sidecar tests remain excluded.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| XLSX cross-save history snapshot lineage through `9f971ed`     | Retains serializable Univer undo/redo across ordinary save/reopen Session replacement, drops closure-backed renderer mutations, clears load decoration, and skips unsafe sheet-identity/two-phase structural cases. Browser table registration now waits for its native mutations, retains file column labels, and suppresses the default theme over file-rendered style.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| XLSX Conditional Formatting snapshot lineage through `9f971ed` | Retains formula-range folding/windowing and complete highlight-rule hydration, including error predicates, case-insensitive text, stop-if-true, dxf borders/number formats, nonnumeric operands, and native data-bar options. The optimization narrows only engine registration; original rule ranges, Undo, and OOXML save remain unchanged.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| XLSX cross-highlight snapshot lineage through `9f971ed`        | Retains the native active-cell row/column reading aid as one bounded Univer canvas extension per worksheet, with local preference persistence, theme refresh, streamed-sheet attachment, and complete disposal. It does not mutate document state or add AI search.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| XLSX lazy-find snapshot lineage through `9f971ed`              | Extends Univer's native Find/Replace session over unstreamed file rows, merging loaded and file-backed hits while honoring journal shadows, filters, sheet/order navigation, native replacement/Undo, and a 400,000-cell browser scan budget. Scan constants and localized status copy are format-local; no AI search source is retained.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| XLSX error-checking snapshot lineage through `9f971ed`         | Retains Formulas › Error Checking for loaded and streamed workbooks. The bounded browser scan observes session edits and structural mappings, includes computed journal formula results, loads distant targets before navigation, and never imports the upstream AI-search module.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| XLSX Watch Window snapshot lineage through `9f971ed`           | Retains the native non-modal formula inspection panel with stable sheet/cell identities, a bounded 20-cell watch set, live value/formula refresh, sheet-rename tolerance, and explicit removal. It is session-local read-only state and does not enter workbook revision or persistence.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| XLSX Merge Workbooks snapshot lineage through `9f971ed`        | Adapts the Electron multi-file source sessions to browser-owned secondary sessions and a standard multi-file picker. Imported sheets retain cached values, styles, merges, row heights, and column widths through native Univer commands and the existing save journal; `office_merge_local_workbook` supplies the typed staged-byte route.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| XLSX embedded-OLE snapshot lineage through `9f971ed`           | Adapts sidecar OLE discovery to the browser package reader: `oleObjects`, objectPr anchors, legacy VML fallback anchors/frames, cached raster or metafile previews, and friendly ProgID captions render read-only. Opaque embeddings and preview parts remain byte-preserved, while worksheet/VML/drawing/table/chart references shift with structural edits.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| XLSX Office color-palette snapshot lineage through `9f971ed`   | Replaces raw browser color inputs across the Ribbon, Format Cells, chart format pane, and floating chart editor with one accessible Office palette containing theme shades, standard colors, Automatic/No Fill, and More Colors. Picks retain the existing native Univer command, Undo, journal, and save/reopen paths; Electron chrome hooks remain excluded.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| XLSX Save As toolbar snapshot lineage through `9f971ed`        | Retains the dedicated quick-access Save As command for clean or dirty file-backed workbooks, routed through the existing browser package save-as target selection with localized copy and its distinct glyph.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| XLSX defined-name snapshot lineage through `9f971ed`           | Retains Use in Formula and top-row/left-column Create from Selection, including Unicode label normalization, lazy file-extent bounds, duplicate avoidance, native Univer name history, OOXML save, and typed `xlsx.defined_name.create_from_selection` parity.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| XLSX snapshot lineage through `9f971ed`                        | Selectively admitted the browser-safe native spreadsheet work for OOXML namespace/relationship fidelity, Rich Data, shared and future formulas, themes, protection metadata, complete 1904 date-system parsing/display/pivot semantics, calculation control, cached results, IFS behavior, formula/delete guards, center-continuous, shrink-to-fit, fill-isolation, text-rotation, workbook-MDW/default-column-width layout, native number-format `*x` fill, cached/fixed/spacer row-height semantics, row/column default-style rendering, explicit empty-string/style-only cell streaming, active-cell data-validation chrome, selected-only non-overlapping visual deletion, structured table-reference thresholds, rich-text subscript/superscript open-edit-save fidelity, and sparse chart-cache, category-axis label, line-style, and legend rendering, browser-side `cellXfs`/dxf/Conditional Formatting hydration, blank coercion, priority/shadow semantics, formula-threshold folding, color-scale clamping, and native data-bar bounds, exact file print settings and page-specific header/footer layout, fit-to-page printing, manual page breaks and page-break preview, criteria comparison, selection clearing, and CSV serialization. Electron/preload/IPC, native sidecar, recovery shell, desktop PDF printing, AI, account, telemetry, and enterprise sources remain excluded. |
| PDF snapshot lineage `d5558b6` through `2239cce`               | Retains the candidate page/thumbnail lifecycle, threaded comments, password read-only open, signature library/drop placement, paragraph text editing and styles, page organization, separate-file split/merge/N-up outputs, reading-position state, Office colors, and native bug fixes. Main-process annotation/page/text algorithms are adapted into browser-owned domain and host modules with typed Registry parity and mounted byte-level page Undo/Redo. AI, OCR sidecar, account naming, generated-document output, Electron/preload/IPC, desktop filesystem/PrintDialog, encryption-preserving save, and enterprise source remain excluded. |
| DOCX snapshot lineage through `9f971ed`                        | Admitted the candidate DOCX engine, non-AI renderer modules, fonts, native tests, dropdown/popover primitives, and browser-authority adaptations. This covers parse/save fidelity, pagination/sections/columns, tables, drawings, notes, review UI, shortcuts, and formatting commands.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| `93b8938`                                                      | Admitted and connected per-section widths/margins and percentage-table layout, including gap header/footer alignment.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |

Apache-2.0 attribution remains intact. Newly adapted files carry prominent modification
notices. Mounted Session authority and Save target binding are unchanged. The new
`docx.image.set_z_order`, the XLSX source-current routes, and seven PPTX native routes raise the
generated Registry to 103 DOCX / 123 XLSX / 81 PPTX / 32 PDF / 25 Markdown / 364 total operations;
the user gesture and Agent command share one native transaction and Undo path. The previous approved release capture becomes
historical after these source changes; the source-current gate is not relaxed.
Generated plugin HTML resources were rebuilt from the workspace; the gate regenerated
`apps/mcp-server/src/generated/release-readiness.json` as not ready. These generated
outputs introduce no additional upstream source. Functional results are in the linked review.

The source baseline is the GenOffice community repository at commit `dc4d7e5927864498913b7ba42d0da06cc7cf628e`, licensed under Apache-2.0. Enterprise `ee/` source is outside the migration boundary and was never copied.

See [`provenance.md`](provenance.md) for the file-level extraction/modification record and [`roadmap.md`](roadmap.md) for future format gates.

The 2026-09-04 XLSX bootstrap refinement changes only owned packaging and browser
adapter loading: static dependencies are recorded during packaging, dependency-free
lazy modules remain bytes through Blob construction, and ZIP/XML package I/O loads on first
`openBuffer`. It neither moves upstream areas nor removes retained behavior.
The 500 ms bootstrap, 1,400 ms total, and 11 MB entry gates remain fixed; current
release authorization is recorded in [`../../release/validation.md`](../../release/validation.md).

ADR 0017 supersedes only the later identity-entry choice. Codex rejects HTML above 10,000,000
UTF-8 Blob bytes before iframe mount, so XLSX now compresses the entry in the same module vault,
shares the four Office fallback font binaries across Aptos/Calibri/Carlito, and enforces the host
limit in packaging tests and asset measurement. All retained modules and the 11 MB inflated-entry
gate remain unchanged; source-current release evidence must be recaptured.

The 2026-09-07 source-current recapture exposed a packaged XLSX startup deadlock after locale copy
was moved behind a top-level dynamic import. The locale catalog remains a deferred module, but
`LocaleProvider` now starts that import after React mounts and advances a catalog revision when it
settles, so the shell rerenders translated copy without blocking the retained Univer canvas commit.
The compressed entry loads required cell-font aliases from the same module vault,
the App installs Univer in a layout effect, and the operation registry loads only when a command is
dispatched. This restores startup without moving renderer authority, removing locales, or changing
the fixed startup and entry budgets. Packaged-graph, cold-start, locale, and staged-open tests cover
these boundaries.

This table records current code and historical accepted milestone evidence, not
current release authorization. ADR 0003 rejects simplified
replacements as target architecture. All five formats have crossed their format-local retained
state-changing command parity audits, R6-01 closes the shared release gates through the
source-fingerprinted evidence defined by ADR 0005, R6-02 replaces fixed command polling under ADR
0006, R6-03 traces and bounds Markdown staged loading under ADR 0007, and R6-04 traces and bounds
XLSX cold start under ADR 0008. R6-05 decomposes and optimizes the remaining XLSX bootstrap
hotspot under ADR 0009 without changing renderer authority or capability. R6-06 implements ADR
0004's bounded summary/detail Manifest discovery, stable session-aware availability, and response
size gates without adding tools or resources. R6-07 implements the revision-guarded
`office_execute` transaction envelope, session-scoped idempotency journal, typed pre-dispatch
validation, and ACK-owned timeout/replay semantics. R6-08 removes the old `operation` + `arguments`
Adapter and legacy response branch after migrating all repository callers and tests; packaged smoke
guards the transaction-only public schema. R6-09 removes all thirty-six public-era aliases from the
five format registries and generated Manifest. Internal staged-file transport uses each format's
canonical `*.document.load_staged` operation; the remaining alias set is empty.

The 2026-09-14 interface-language slice adds one shared browser-local preference and accessible
toolbar selector across DOCX, Markdown, XLSX, PPTX, and PDF. `system` remains the default, explicit
choices persist and synchronize across same-origin editor views, and each locale provider updates
without remounting its retained renderer. XLSX applies the resolved locale to Univer and discards
stale deferred locale loads. This presentation-only state does not change the public tools,
operation registries, Session/view identity, document revision, native history, recovery, or Save.
The exact modified upstream paths and test scope are recorded in `provenance.md`.
Because this source slice postdates the approved capture, generated source-current readiness is
`false` until fresh release evidence is reviewed.

| Area                                                                                       | Upstream disposition           | TandemFolio status                                                  | Notes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| ------------------------------------------------------------------------------------------ | ------------------------------ | ------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `apps/docs/src/renderer`                                                                   | Selectively retained           | Retained command parity complete; release evidence approved         | Browser file operations replace the preload boundary; the common Host Bridge routes acknowledged Agent mutations into the mounted editor and supplies display-mode and lazy bundled-font access. One hundred three DOCX descriptors cover the retained command inventory, including image stacking and the previously closed text, references, revision, design, structure, drawing, and persistence families. Registry and retained UI share native edit kernels, deterministic identities/content, Undo or renderer-owned journals, recovery, and save/reopen projection as appropriate. The 2026-09-05 candidate's applicable non-AI native renderer work is integrated. The 2026-09-07 source-current gate generates `ready: true`. Prohibited product areas remain excluded.                                                                                                                                                                                                                                                                                                                                                              |
| `apps/sheets/src/renderer`                                                                 | Selectively retained/adapted   | Candidate-native XLSX migration complete; release evidence approved | `main.tsx` mounts the community `App.tsx` directly. The 123-operation XLSX registry (120 Agent-visible, three internal) covers every retained state-changing command through mounted Univer/file-journal state. Candidate-native formulas, styles, layout, charts, OLE, printing, protection, navigation, inspection, merge, colors, browser package fidelity, Undo, and save/reopen behavior are connected. Locale copy loads after mount and triggers a translated-shell rerender instead of blocking the canvas; the App graph is statically linked into the compressed entry, required font aliases settle before first measurement, and the operation registry loads on first dispatch. Blank sessions gain a renderer-owned OOXML package with stylesheet/theme parts behind the first-commit barrier; exact recovery repairs older blank packages, and save establishes added worksheet identities before replaying sheet-scoped mutations. ADR 0017 keeps the complete MCP App HTML under Codex's 10,000,000-byte limit; the 2026-09-08 source-current gate records `ready: true`, and later source drift still fails closed. See [`xlsx-capability-inventory.md`](xlsx-capability-inventory.md).                                                                                                                                    |
| `apps/sheets/src/host/browser-workbook.ts`                                                 | TandemFolio-owned host adapter | Browser OOXML package boundary; not a renderer                      | Supplies browser-only package open/save to the mounted community App across cells/formulas, layout, validation/CF, hyperlinks, tables, protection, sparklines/outlines, drawings/media, notes, Pivot parts, page setup, tab color, and worksheet duplication/visibility. Unsupported or lossy OOXML states fail explicitly rather than silently diverging.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| `apps/slides/src/renderer`, `src/main/edit-text.ts`                                        | Selectively retained/adapted   | Source-current native parity complete; release evidence approved    | The pinned 80 permitted renderer paths remain present, and applicable native engine/render/editor changes from the 205-path reviewed candidate are selectively admitted. AI, Agent lifecycle, desktop font-service, Electron/IPC, and generated-page-only paths stay excluded. The 81-operation PPTX registry (80 Agent-visible plus staged load) covers every retained mutation family through one `BrowserPresentation`, native history, recovery, renderer refresh, and package save seam. A machine-checked producer baseline has no missing entry; export/print/show are host effects. The 2026-09-07 source-current evidence is approved and later source drift still fails closed. See [`pptx-capability-inventory.md`](pptx-capability-inventory.md).                                                                                                                                                                                                                                                                                                                                                                                  |
| `apps/pdf/src/renderer`, `src/domain`                                                      | Selectively retained/adapted   | Candidate-native PDF migration complete; release evidence approved  | The applicable non-AI PDF snapshot lineage through `2239cce` is integrated behind the mounted browser host. Threaded comments, paragraph text editing/movement/styling, password-protected read-only open, page/thumbnail lifecycle, reading-position restore, signature library, blank creation, page insertion/replacement/crop/size, split/merge/N-up output, and persistence failure handling are retained. The 32-operation Registry (29 public, three internal) covers every retained document mutation; immediate page writes share a bounded whole-document Undo/Redo journal. AI, OCR sidecar, account naming, Electron/preload/IPC, encryption-preserving save, desktop PrintDialog, generated-document output, and `ee/` remain excluded. The 2026-09-07 source-current evidence is approved and later source drift still fails closed. See [`pdf-capability-inventory.md`](pdf-capability-inventory.md).                                                                                                                                                                                                                           |
| `apps/markdown/src/renderer`                                                               | Selectively retained           | Retained parity and R6-03 staged-load gate complete                 | Twenty-one pinned non-AI renderer files are present plus browser/operation adapters. Twenty public operations plus two internal routes have generated visibility and exact Broker/renderer validation. R6-03 ACKs decode/parse/TipTap-install/React-commit phases only after committed state is visible; TandemFolio candidate guards remove quadratic non-matching list/table tokenizer probes while retaining actual syntax behavior. Approved schema-v4 evidence retains the five-second canonical-large ceiling introduced in R6-03. See [`markdown-capability-inventory.md`](markdown-capability-inventory.md).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| `packages/docx-engine`                                                                     | Retained                       | Product workspace                                                   | Format engine with provenance preserved; the retained section writer serializes explicit column spacing, while original/new image writers persist non-destructive source crop and materialize a missing minimal picture transform container before applying rotation/flip state.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| `packages/pptx-engine`, `packages/pptx-render`                                             | Retained and browser-adapted   | Product workspace                                                   | Browser-safe crypto/compression paths drive the PPTX visual editor; Node streaming save is isolated to the `node-file` subpath.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `packages/file-parse`, `packages/font-metrics`, `packages/i18n`, `packages/ui`             | Retained                       | Product workspace                                                   | Shared community infrastructure; AI-only UI components were removed from `packages/ui`. `file-parse` is retained only for later format review and is not reachable from DOCX.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| `packages/operation-contract`, `tools/{generate-operation-manifest,operation-catalogs}.ts` | TandemFolio-owned              | R1 foundation; R6-09 canonical public names complete                | Defines only format-neutral descriptors, transactions, errors, validation results, bounded schema validation including enum/item/range/string-length/pattern constraints, deterministic manifest generation, and drift checks. The product catalog entry aggregates all five serializable catalogs without importing renderer handlers. R6-09 removes the thirty-six public-era aliases; a cross-format test fixes the complete remaining alias set at empty, including staged-file transport.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| `packages/host-bridge`, `apps/mcp-server/src/{session-store,transaction-journal}.ts`       | TandemFolio-owned              | R6-10 exact Session/view isolation complete                         | All five formats use one shared live-session bridge for R6-02 wakeable bounded polling, staged-byte hydration, recovery-before-ACK, display mode, and lazy bundled fonts. R6-10 makes each mounted `(sessionId, viewId)` immutable, grants one Broker-enforced view lease per Session, waits for the lease-bearing show result before polling, defaults creation to an isolated blank Session, and restores known work only by exact id. Duplicate views cannot poll, acknowledge, transfer Session bytes, write recovery, or disconnect the owner. Markdown and XLSX retain strict traced first-poll readiness boundaries; transport retries preserve one-shot startup evidence until a poll succeeds. R6-07 separates command completion from each caller timeout and journals session-scoped fingerprints/results, so completed or in-flight replay does not redispatch and staged bytes remain available through final acknowledgements. The bridge now retains and retries an unconfirmed ACK before another poll, the Broker accepts the exact duplicate settlement after a lost response, and context exposes whether the single command is queued or active. Snapshot read failure falls back to the last lightweight context rather than stranding an applied mutation. R6-18 bounds hidden/occluded animation-frame settlement so an already-delivered command still reaches ACK. R6-08 requires the public transaction envelope; R6-09 makes Registry ingress canonical-only. Public tools, five UI resource bindings, renderer authority, and one-revision-per-ACK are unchanged. |
| DOCX Electron `main`/`preload`, IPC, updater, and build trees                              | Imported as migration input    | Removed                                                             | Browser and MCP host adapters now own the DOCX runtime boundary.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Standalone Electron shell, Electron E2E harness, and updater scripts                       | Imported as migration input    | Removed                                                             | These host-only areas remain outside the renderer product boundary. The Markdown renderer is no longer grouped with this removal.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| DOCX renderer AI folders and shared AI composer/markdown components                        | Imported as migration input    | Removed                                                             | Generic document commands and live-text helpers were re-homed under `renderer/editor`; provider and attachment workflows were discarded.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| AI/model, login/account, telemetry, Electron main/preload/IPC, old sidecars                | Imported as migration input    | Removed from current code and prohibited in all five target formats | Product dependency audit is empty for the deleted packages and Electron. Marketplace `policy.authentication` is required Codex install metadata, not application authentication code.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| `ee/`                                                                                      | Not imported                   | Prohibited                                                          | Enterprise source has a separate boundary and must never be copied or inspected for migration.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |

## Modification policy

Retained files continue to carry the repository-level `LICENSE` and `NOTICE`. Materially rewritten or newly created TandemFolio code uses the TandemFolio namespace. The ledger must be updated whenever a retained upstream area is removed, replaced, or admitted into the product build.

## 2026-09 editor reliability repair

### 2026-09-03 explicit document replacement

ADR 0015 distinguishes exact Session continuation from whole-document replacement. PPTX's existing
`document.create_blank` operation now requires `confirmReplace: true` before resetting a named,
dirty, or undo/redo-bearing presentation. The default rejection occurs before Save unbinding or
native replacement; explicit new retains the existing separate-output behavior. The shared Skill
preserves the current document for follow-up generation in all five formats. No upstream file or
other format's operation surface changes; owned paths and regression scope are in `provenance.md`.

### 2026-09-03 user-directed continuation

ADR 0014 partially supersedes ADR 0013's visibility-only eligibility and unbounded wait duration.
All five formats expose **在此继续编辑** on a waiting same-view replica, selecting that mount and
requesting a cooperative fresh checkpoint even when the old owner still reports active. Prepared
handoffs cannot be retargeted; input, pending command/upload, native restore, and revision fences
remain intact. Automatic waiting ends after 30 seconds. Yielded mounts remain suspended until
explicitly selected, while uncertain transport outcomes stay locked pending lease reconciliation.
An explicit selection received during an in-flight ordinary retry is retained for the next poll;
the waiting UI disables duplicate actions and reports the pending safe handoff until it settles.
This changes only shared owned transport/status code and tests, not format renderers, formal Save,
or the public tool inventory. See `provenance.md` for paths and `development.md` for validation.

### 2026-09-03 cooperative replay handoff

ADR 0013 partially supersedes terminal same-view conflicts: a visible replay requests a fresh native
checkpoint from the hidden owner, then restores under an exclusive transferred lease. The bridge
blocks editing until restore/ACK, retains location visibility, pauses hidden waiting/yielded views,
and stops automatic retry after checkpoint failure. Prepared handoff rejects Agent mutations and
formal saves; pending uploads/commands prevent preparation. Abandoned idle owners still use the
30-second liveness limit. No cross-Session adoption, forced active-owner takeover, new renderer, or
formal Save on switching is introduced. One app-only tool is added; public tools stay unchanged.
The owned-file and packaged five-format regression scope is recorded in `provenance.md`.

### 2026-09-03 exact resume and Save-target completion

ADR 0012 extends the prior repair across all five formats. Cold mount identity prevents replayed
show results from competing as one owner; rejected mounts stop polling and expose explicit retry.
Owner contact keeps a lease alive, and takeover of an abandoned lease requires 30 seconds idle and
no pending/active command. Exact restore prefers the Session's checkpoint, otherwise its bound
formal file, and never adopts another task's document. Native restore failures stay visible.

Browser-selected replacement detaches the previous Save target and retires old uploads before
native load; the bridge serializes any concurrently delivered command behind replacement and a
forced checkpoint. Committed bound Save retires older recovery; Export Copy does not. Each editor
displays/copies the committed absolute path. XLSX canonical Save preserves the existing target,
explicit clean saves persist, and recovery uses the same package serializer in memory without
entering the formal-save transport. PDF explicit clean saves now write instead of returning a false
success, and DOCX synthetic source identities preserve the filename required for first persistence.
The modified upstream and owned paths are listed in
[`provenance.md`](provenance.md). No legacy-data migration, renderer replacement, or release-gate
exception is included.

The new packaged-browser lifecycle suite covers all five native saved-file reopen paths, clean
browser imports and exact checkpoint resume, plus multiple rejected PPTX mounts. This focused repair
evidence does not replace the missing source-current release matrix.

### Earlier reliability slices

This repair pass preserves the existing renderer boundary and closes observed host/runtime defects:

- Markdown Quick Access export/open/print/fullscreen actions use localized SVG icon buttons, and
  exact ProseMirror whole-document selections normalize to editable content bounds.
- DOCX, Markdown, XLSX, PPTX, and PDF file/open, save, and fullscreen controls use the same
  format-neutral SVG chrome primitives with localized accessible names and no visible button text.
  DOCX anchors its File menu outside the horizontally scrollable tab row so Open, Save, and Save As
  remain visible and clickable instead of being clipped by the Ribbon. PPTX also removes the
  obsolete macOS Electron traffic-light inset so its File control starts at the embedded Ribbon's
  leading edge.
- PDF empty mounts stop waiting for a nonexistent pending file; late staged opens still dispatch to
  the mounted renderer. PDF recovery snapshots serialize pending live edits without changing the
  open source or triggering a download.
- XLSX standalone first Save obtains a browser file handle, writes and closes it, then reopens the
  resulting bytes before reporting success; later Save reuses the same handle. Recovery uses the
  same package writer against an in-memory clone, and empty conditional-format rule sets now mark
  metadata loaded.
- DOCX, Markdown, XLSX, PPTX, and PDF embedded saves use the lease-checked app-only local persistence
  protocol instead of sandbox-blocked anchors, iframe pickers, or the unavailable MCP Apps host
  download capability. Each renderer supplies its format-owned serialized bytes; the Broker accepts
  bounded ordered chunks, flushes a same-directory temporary file, and atomically renames it. An
  opened file binds normal Save to its exact path, new files receive Session-isolated output paths,
  Save As rebinds, PDF Export Copy does not, and `office_get_context.filePath` exposes the verified
  result. PPTX retains its editable Save As name; standalone Save continues to reuse its granted
  browser file handle.
- PPTX blank-slide operations explicitly request renderer refresh, so the reported slide count,
  thumbnails, active index, and subsequent object commands observe one updated deck.
- Recovery storage is session-scoped; ordinary creation is blank, exact reconnect cannot restore a
  different task's document, and newest-snapshot recovery is explicit only. Each of the five show
  tools grants a fresh view lease; a mounted iframe binds only from that lease-bearing result and
  cannot switch Session. Duplicate views cannot poll, acknowledge, transfer bytes, write recovery, or
  disconnect a healthy owner. Hidden editors retain one bounded command long-poll and suspend periodic recovery
  serialization. Nested viewport intersection becomes authoritative after its first observation, so
  visible-task editors that scroll offscreen suspend while responsive pinned-summary transitions
  that remain intersecting stay painted. Browser content-visibility lifecycle additionally pauses
  renderer-heavy work: DOCX/Markdown release document DOM, XLSX releases Univer Canvas backing
  stores, PDF cancels page/thumbnail renders and releases their canvases, and PPTX releases its Konva
  workspace, all without remounting the iframe or replacing the format-owned state/undo authority.
  All five formats expose monotonic persisted-state recovery versions, preventing unchanged dirty
  documents from repeated serialization. DOCX also flushes pending protected-table/textbox edits
  before releasing node views.
- DOCX, Markdown, and XLSX chrome now shrink to compact host panes; all five formats pass the shared
  280 px visibility/no-body-overflow gate, with wide Ribbon content scrolling internally.
- The bundled Skill now closes a new deliverable's first successful generation pass with exactly
  one canonical format-owned `*.document.save` transaction. Browser destination/permission prompts
  remain user-controlled, cancellation is not reported as delivery, and later edits are not saved
  implicitly unless requested or covered by the renderer's AutoSave preference.

## Current verification

These checks describe the current source tree and generated plugin. Format-local parity is complete;
the prior approved R6 evidence is no longer source-current after this responsive-host repair, so the
formal release gate intentionally fails closed. The last approved generated projection remains a
historical build input and cannot authorize a new package. Three formal recaptures passed DOCX,
Markdown, PPTX, PDF, and every visual comparison, but the busy local host measured XLSX bootstrap
p95 at 647.6, 536.8, and 609 ms against the unchanged 500 ms ceiling. Functional gates below pass;
release readiness remains pending a source-current formal capture on the canonical idle host profile.
R6-02 still closes fixed-poll command latency, R6-03 closes Markdown staged-load observability and
the canonical-large five-second budget, and R6-05 retains strict XLSX subphase evidence and fixed
resource/performance budgets.

- Typecheck: host bridge, five renderers, and MCP server pass the root typecheck graph.
- Operation registry foundation: fixture and real multi-format product manifests pass deterministic
  `--check`. The generated Manifest contains 364 operations: 103 DOCX, 25 Markdown, 123 XLSX, 81
  PPTX, and 32 PDF. All five retained-command producer mappings have no missing entry.
- Tests: the root workspaces execute 408 passing test files plus one environment-conditional skip,
  for 4,904 passing assertions and one skipped assertion. Workspace assertions are Operation
  Contract 24, Host Bridge 49, DOCX 1,686, Markdown 165, XLSX 1,990 plus one environment skip,
  PPTX 266, PDF 332, and MCP server 392. The separate PPTX engine and render suites add 836 and 245
  passing assertions respectively; the separate DOCX engine suite adds 996 passing and one
  skipped assertion. These include wakeable-poll/startup-
  trace lifecycle, five-format isolated/exact Session recovery, exclusive view-lease enforcement,
  immutable iframe binding, schema-v4 release-evidence failure modes, installed-Skill/Manifest drift,
  and the empty-alias Product Manifest guard.
- Round trips: DOCX surgical fixtures including inserted/replaced-image persistence; XLSX
  formula/style/merge/chart/pivot/unknown-part retention; PPTX text/object/slide lifecycle with
  unknown-part retention; PDF text/image, annotation, generated-stamp, metadata/page, and AcroForm
  persistence.
- Product graph: no Electron, updater, GenOffice AI provider, agent-core, ai-search, or project-store dependency.
- Source boundary: Markdown, XLSX, the pinned 80 permitted PPTX renderer files, and all 33 permitted PDF renderer files are restored. PPTX additionally selects applicable native engine/render/editor work from the 205-path reviewed candidate while excluding its AI, Agent lifecycle, desktop font-service, Electron/IPC, and generated-page-only paths. XLSX excludes exactly 20 `renderer/ai` files, 14 AI composer assets, and `i18n/strings-ai.ts`; the bundled optional Univer render-metrics token is locally inert and does not include the upstream telemetry module.
- Generated plugin: the artifact contains eleven Agent-visible tools, fifteen app-only transport tools,
  five resources, and self-contained DOCX/Markdown/XLSX/PPTX/PDF editor assets; the install-like real
  MCP smoke passes.
- Browser smoke: all five standalone entries have mount coverage. All five formats are active in the
  shared 25-scenario host-width matrix; PPTX and PDF retain their format-specific width suites. The
  complete 144-scenario Playwright run includes the cross-format icon-only chrome contract, the
  PPTX zero-leading-inset regression, the responsive pinned-summary paint regression,
  one-load offscreen release/resume and per-version recovery regressions for all five formats, the R6 metric tracer, four-phase committed Markdown load,
  one-shot four-phase XLSX cold start, canonical budgets, bounded-poll wakeup, format interaction,
  user/Agent state convergence, persistence, initial size-before-poll/fullscreen ordering, and one
  iframe mount across fullscreen entry and exit.
- PDF community evidence: 35 PDF test files / 332 tests pass. Focused source-current coverage adds
  threaded comments, password-open lifecycle, paragraph movement/styles/deletion, page organization,
  split/merge/N-up output, signature library, save failure, and mounted byte-level page Undo/Redo to
  the existing real-host scenarios. The 32-operation Registry owns all retained mutation producers;
  public legacy names are rejected, staged byte routes remain internal, and release readiness remains
  fail-closed pending a source-current formal capture.
- PPTX operation evidence: the Slides workspace passes 21 files / 266 tests. Eighty-one registry descriptors cover the retained mutation inventory with exact validation, shared renderer/history/recovery/package paths, canonical public dispatch, real-fixture host/save-reopen evidence, and a complete producer baseline. The earlier R6-01 evidence is historical and the source-current gate remains fail-closed.
- XLSX verification: the format test suite, community-renderer browser scenarios, Codex
  width/fullscreen matrix, and R6-05 aggregate/subphase startup tracer run against the same mounted App. The final
  command audit requires every exact replacement ID to exist in the XLSX catalog.
- Resource guardrails: generated resources measure DOCX 3,519,897 raw / 990,721 gzip, Markdown
  2,573,562 / 936,420, XLSX 8,721,880 / 6,467,162, PPTX 3,891,323 / 1,146,141, and PDF
  6,722,930 / 3,396,388 bytes. Raw ceilings are 3,650,000 / 2,750,000 / 10,000,000 /
  4,000,000 / 7,000,000
  respectively. XLSX additionally caps the inflated initial executable entry at 11,000,000 bytes;
  optional modules remain compressed in the same HTML resource. PDF includes gzip-compressed PDFium WASM for retained browser content-stream
  editing; its edit fonts remain lazy external assets. Budgets are regression signals, never
  reasons to delete retained capabilities.
- Production dependency audit: as of 2026-08-28, `npm audit --omit=dev --audit-level=high` reports 45 high-severity transitive findings rooted in the pinned Univer dependency on vulnerable `nanoid`; npm reports no available fix. The operation-contract workspace and R2-01 through R2-110 integrations add no new external package to the pinned renderer dependency chain; R2-74 declares the already-installed `@univerjs/sheets` package directly because format-copy, column-width-copy, and outline actions consume its native mutation contracts.

### 2026-09-06 Markdown native capability sync

- Reviewed `dc4d7e5927864498913b7ba42d0da06cc7cf628e..f2c3d0879df29622d5a447935d2b4aeac033544d`
  and selectively retained every applicable non-AI Markdown-native delta. AI panels/tools, account,
  telemetry, Electron main/preload/IPC, conversion caches, custom resource protocols, and `ee/`
  remain outside the product graph.
- Added inline/block LaTeX parsing and KaTeX editing, strict currency disambiguation, slash insertion,
  click edit/delete, native Undo, Markdown reopen, DOCX OMML/fallback output, and print CSS.
- Added bounded canvas zoom shared by status controls, shortcuts, pinch/wheel, table/block coordinate
  corrections, 19 locale labels, and `markdown.view.set_zoom`.
- Adapted shared Dropdown/popover dismissal, code-copy rejection/timer cleanup, and complete block-menu
  listener/style teardown.
- Replaced dropped overlapping saves with a serialized queue. Extended the session save transaction
  with renderer-planned opaque companion assets: safe Markdown/HTML scanning, content-addressed
  deduplication, Save As rewriting, traversal rejection, collision checks, rollback, document-last
  commit, and session-owned hash-checked orphan collection under ADR 0016.
- Added `markdown.math.insert`, `markdown.math.set`, and `markdown.view.set_zoom`; Markdown now owns 25
  operations and the generated product Manifest contains 364. Source-current release evidence must be
  recaptured, so the readiness gate remains fail closed.

## 2026-12-03 five-format community port

The [December review](upstream-review-2026-12-03.md) records each retained capability, its upstream evidence and its format-owned UI, MCP and file path. All edits use the mounted editor. DOCX redline export uses the lease-bound export-copy sink. XLSX preserves existing x15 timelines and their shared caches. The subsequent port writes new month-granularity timelines as x15 parts with workbook and worksheet relationships. The port also covers native table filters and statistical PivotTable aggregations, PPTX slide sizing and handout layouts, DOCX character-unit indents, Markdown highlighting and PDF search and text markup. The source baseline stays pinned and release readiness requires new evidence.

### Additional December regressions

The December review links per-format behavior records with individual upstream PRs and executable regressions. The Markdown renderer retains source styles during rich-text editing and routes inline marks, pictures and math through TipTap. PDF link placement shares drawing history, writes native URI or page destinations, and reopens through PDF.js. Its comments panel reads existing and pending threads from the mounted document. The OOXML owners cover workbook XML and chart data, Word review decisions and hyperlink/table preservation, and PowerPoint layout and package round trips. [Format-by-format evidence](upstream-review-2026-12-03.md#本次追加核对)

The packaged host scenarios include unsaved Word text and ordinary same-shape table revisions, changes to an existing Excel table style, PivotChart and slicer/timeline parts alongside their native history, PowerPoint chart data, Markdown source and footnotes, and PDF annotations and editable text. Each format record specifies the behaviors that still need parity or desktop validation.

### December follow-up for everyday editing and file fidelity

- DOCX comparisons produce independent redlines for ordinary table row and column edits. The review editor applies group decisions, native Undo and physical save/reopen. Footnote and comment text patching preserves empty paragraphs, fonts and entity spelling in unchanged runs.
- The Sheets Select Data dialog and `xlsx.chart.set_series` share series types and primary/secondary axis assignments. The mounted pivot dialog, `xlsx.pivot.add` and `xlsx.pivot.update` share value modes and their base coordinates. Existing worksheet note artwork and author metadata are preserved during save.
- PPTX can copy selected objects to the clipboard as a transparent PNG. Outline, fill and position are captured from the mounted presentation. Master and layout artwork can be inserted through the drawing canvas or `pptx.master.object.add`.
- Markdown exports Word footnotes from the toolbar and MCP, reusing a number for repeated references. PDF scan upscaling and zoom to 800% use a bounded bitmap and the full logical text layer.

The [file-level provenance](provenance.md#december-follow-up-for-the-five-browser-renderers) and
[format records](upstream-review-2026-12-03.md) list the participating source, regressions, supported inputs and limitations.

### December 3 follow-up through 8f303083

| Owner | Adapted behavior and verification |
| --- | --- |
| Docs | Native text revisions in corresponding header/footer parts, scoped summaries, accept/reject via TipTap history, physical save and reopen. Verified against matching and shared parts and a LibreOffice DOCX round trip. |
| Markdown | Native Word note links with part-local relationships and formatted labels. A note edit retains the hyperlink’s unaffected text. Verified the repeated number and clickable destination in a LibreOffice PDF. |
| Slides | Table Design and the existing typed style route write native GUIDs and row/column flags, retain direct cell formatting and share Undo, Redo and Save. |
| Sheets | The browser workbook address map and indexed sheet dimensions serve small range reads on sparse sheets. The desktop indexer, tab manager and native printer configuration from the three newer upstream commits use host-specific services. |

[Candidate review and format records](upstream-review-2026-12-03.md)

### December 4 Word review and large Excel workbooks

- Word compares paragraphs, complete page fields and embedded pictures inside matching section stories. The new review copy shares the mounted editor’s decision and Undo paths. LibreOfficeDev renders accepted and rejected two-page files with the corresponding field values and logo.
- Sheets indexes worksheet XML cooperatively and decodes shared strings and cell pages on demand. The active sheet installs bounded static cross-sheet dependencies through the retained Univer instance. Range edits, Undo, Redo and Save use the existing workbook session. Saved native formula caches carry changed values from the mounted calculation.

[December review and verification](upstream-review-2026-12-03.md#12-月-4-日续迁)

## December 4 ordered migration — DOCX comparison

The Review ribbon and `docx.document.compare` carry the comparison level, ignored text differences, note-body selection and movement detection to the mounted preview and independent export. Footnote, endnote and paired move decisions use the existing ProseMirror transaction, undo and save. The DOCX build stores the shared ribbon dictionary keys once for all 19 installed translations. [Ordered worklist](upstream-review-2026-12-03.md#12-月-4-日按表顺序续迁) · [DOCX migration and tests](upstream-2026-12-docx.md#比较设置和注释正文)

Nested page/conditional fields and multi-paragraph header or footer fields retain their instructions, cached display and delimiters through comparison and review. Each old or new field can be resolved in one review decision. [Word field tests](upstream-2026-12-docx.md#嵌套域与跨段域)

Header/footer table rows use native Word row revisions. Cell text, including text in an existing nested table, uses the same run and paragraph decisions as the surrounding story. The mounted comparison pane shows the old and new values. [Table validation](upstream-2026-12-docx.md#页眉页脚内的表格)

Section header/footer link changes can be reviewed independently even when the inherited and explicit text match. The same decision drives the canvas, the existing MCP operation and the saved section relationships. LibreOfficeDev rendered the expected headers on both pages after either decision. It retained native text revisions but discarded the supplementary link record when resaving a pending review copy. [Section-link validation](upstream-2026-12-docx.md#节引用与续前节)

Ordinary body tables can carry simultaneous row and column revisions alongside changed text in retained cells. The DOCX renderer resolves a complete column against the remaining rows through its native review transaction. Complete header/footer layout tables are tracked by row and removed when their last row is discarded. [Table coverage](upstream-2026-12-docx.md#普通正文表格同时增删行列)

Body comparisons include wording in existing horizontal and vertical merges, text at multiple nested-table depths and tracked rows inside nested tables. Single decisions preserve the remaining Word revisions when saved. A nested-cell review uses the existing mounted table model and native history. [Merged and nested table verification](upstream-2026-12-docx.md#合并单元格与嵌套正文表格)

Header/footer layout tables can track a complete native column alongside wording changes. Body and header/footer tables can represent changed merges on the same grid with row revisions. Physically connected rows belonging to a vertical merge are resolved together. [Column and merged layout verification](upstream-2026-12-docx.md#页眉表格的列与合并区域)

The DOCX Insert ribbon, the on-page header/footer editor and `docx.header_footer.insert_image` now add inline pictures through the mounted section journal. The image relationship belongs to the selected story. Adding a picture to an inherited header or footer copies its existing content and relationships into a section-specific part. [Insertion and preservation tests](upstream-2026-12-docx.md#向页眉或页脚插入图片)

Word comparison retains both native grids as tracked table rows when the grid width changes across a merged layout. Its existing review command now resolves whole paragraphs in body and nested cells, with separate decisions for other authors and retention of anchored inner tables through physical saves. [Examples and verification](upstream-2026-12-docx.md#列数变化的合并表格与内表段落)

The native XLSX timeline can filter at year, quarter, month or day precision and change its displayed level independently. The mounted workbook saves independently edited member fields and visible pivot axes when a slicer and timeline update the same PivotTable. Reopening and restoring a filtered member can grow the pivot into its earlier empty cells, subject to the existing content check. [Timeline changes and evidence](upstream-2026-12-xlsx.md#时间线粒度与筛选保存)

Worksheet slicer and timeline controls now restore, edit and save their full report connections. The journal keys native layout updates by PivotTable part so two reports sharing a cache each retain the correct field filters and axes. [Report connections](upstream-2026-12-xlsx.md#跨工作表的报表连接)

Saved OLAP slicers can be inspected offline in the worksheet and through the typed read operation. The mounted history and downloaded native cache, view and connection were verified after an unrelated cell edit. [Read and save evidence](upstream-2026-12-xlsx.md#离线读取-olap-切片器)

Chart Select Data and `xlsx.chart.set_series` handle column, area and line groups on either axis pair. The chart editor and `xlsx.chart.update` can patch a category or XY series in place while preserving its neighboring groups and links. [Packaged and independent-reader verification](upstream-2026-12-xlsx.md#混合图表的系列与坐标轴)

The streamed worksheet can hydrate fixed A1 targets in INDIRECT and OFFSET, and write the mounted results to native formula caches. A read-only `xlsx.formula.list` page uses the worksheet index and mounted edits, including Undo. Structural deletion examines subsequent formula pages. [Large workbook evidence](upstream-2026-12-xlsx.md#大工作簿的动态引用与公式清单)

Cell-driven INDIRECT and OFFSET can use all stored workbook inputs within the existing 50,000-cell calculation budget. Scrolling preserves edited precedents. Both fully loaded and streamed sheets write their current numeric, string and boolean caches. A bounded first-sheet preview appears during browser file opening. CRC failure leaves the prior sheet and undo stack available. [Formula evidence](upstream-2026-12-xlsx.md#大工作簿的动态引用与公式清单) · [Opening evidence](upstream-2026-12-xlsx.md#大文件打开预览)

Sheets retains local threaded review for XLSX. The Review pane and six typed comment operations read and update the mounted worksheet's native note model. Existing root and reply ownership and resolved state round-trip through native thread and person parts alongside legacy notes. [Behavior and verification](upstream-2026-12-xlsx.md#线程批注)

Sheets imports, previews and edits ordinary-note picture fills using the browser workbook and native note history. The broker stages local image bytes, a typed note operation attaches them and a separate operation clears the fill while retaining the note text. [Retained ordinary-note pictures](upstream-2026-12-xlsx.md#普通备注中的图片)

Sheets reads and appends Excel in-cell picture metadata, renders images in visible cells, and routes local file insertion, replacement and removal through the mounted cell command. Existing rich-value references survive unrelated edits. [Native package and visual evidence](upstream-2026-12-xlsx.md#单元格内图片)

The XLSX Home gallery can create a table or change its style with a workbook-defined palette or one of the 60 built-in Excel styles. The typed style query, table creation and restyling share the mounted workbook catalog. Creating or restyling a table participates in workbook Undo before saving or reopening the native table part. [Style behavior and verification](upstream-2026-12-xlsx.md#工作簿自定义表格样式)

Workbook proofing uses the mounted Sheets text and native history for single corrections and workbook-wide replacements. The Review tab and F7 share the offline dictionary, per-cell and workbook dismissal scopes, and local word learning with the typed operations. [Scope and save evidence](upstream-2026-12-xlsx.md#工作簿拼写检查)

The mounted Sheets calculation engine registers the six basic Excel 365 grouping, regular expression and percentage functions. The existing formula edit, history and save operations handle both newly entered and reopened formulas. [Supported arguments and downloaded workbooks](upstream-2026-12-xlsx.md#分组聚合正则与占比公式)

The Slides chart data grid and typed chart operations edit numeric or blank points in embedded Excel workbooks. Native source ranges may use multiple worksheets, non-adjacent horizontal and vertical areas, and static defined names. Native history restores both the chart and the embedded cells. [Coverage and package round trips](upstream-2026-12-pptx.md#多区域及命名图表数据)

Slides retains canvas editing for translation, vertices, cubic controls and insertion on native motion paths. `pptx.animation.list` reads a bounded page and `pptx.animation.set_motion_path` shares the canvas commit, native history and presentation bytes. The full-sequence operation remains available. [Motion path evidence](upstream-2026-12-pptx.md#运动路径手柄)

Slides writes native GLB 2.0 objects with related model and preview parts. The canvas handle, 3D Model ribbon and typed get/set rotation operations use the mounted presentation. Returning to an older view restores its stored image and object selection. The engine upgrades an older embedded GLB on its first turn and retains untouched copies. [Supported models and save evidence](upstream-2026-12-pptx.md#原生-3d-模型与视图)

Slides records and plays embedded per-slide narration. The recorder, typed set and clear operations, and native undo share the mounted presentation. Clear keeps timings and ordinary media. Capture uses the browser permission prompt. [Recording, native package and reopening](upstream-2026-12-pptx.md#逐页旁白)

Slides resolves native Excel table columns and local OFFSET, INDEX and INDIRECT chart sources for Edit Data and `pptx.chart.update`. The staged write checks the final target addresses before it enters presentation history. Table definitions and pre-existing chart formulas survive an edit. [Supported references and round trip](upstream-2026-12-pptx.md#内嵌表格与动态图表引用)

Slides inserts and updates native Office Math in a text box, at a text caret, in a table cell or in a direct grouped text member. `pptx.equation.list`, `pptx.equation.insert` and `pptx.equation.update` use the same presentation and undo stack as the Insert ribbon. A PowerPoint-authored fixture exercises compatibility fallback refresh and exact undo to the imported slide. [Scope and verification](upstream-2026-12-pptx.md#原生数学公式)

Markdown exports structured Word footnotes and numbered A4 PNG pages from the mounted editor. UI and MCP share the export services and use native history for document edits. The PNG pages are delivered together in one ZIP. The two read-only operations expose exact current source pages and mounted outline positions. The source pin remains unchanged. [Behavior and interoperability](upstream-2026-12-markdown.md#复杂脚注分页-png-与原文查询)

## December PDF embedded files

Ported native embedded-file listing, additions, removals, pending-removal cancellation and exact attachment downloads. Both editing surfaces share the mounted PDF history, recovery and writer. Unit tests examine the name tree and associated-file references. Chromium verifies real staged bytes and mixed UI/MCP undo, downloads and save/reopen. The stdio test covers session ownership and idempotent replay. [Migration evidence](upstream-2026-12-pdf.md#嵌入文件)

## December PDF measurements, numbering and forms

The annotation ribbon and typed PDF operations share calibrated line creation and updates. Save emits Line annotations with endpoints, reading and appearance. The Page ribbon and `pdf.document.apply_bates` add searchable sequential labels in visible page order through the existing native text writer and one undo step. The Form Design ribbon and five typed widget operations share the pending form state, undo and recovery. New widgets and edits to saved widgets are written as native AcroForm fields. Date controls use the existing fill path. The mounted host also hydrates staged page replacements through the same session channel as insertions. [Supported geometry, field types and checks](upstream-2026-12-pdf.md#比例量距与连续编号)

## December 8 five-format migration-start completion slice

The accepted December 3 snapshot and the five per-format entries are indexed in [the dated review](upstream-review-2026-12-03.md#12-月-8-日按迁移开始快照补齐五格式缺口). The operation registry covers Word comparison options and review-by-index, file-table design and sampled What-If values, native DiagramML editing, current-file Markdown block links and paper themes, and PDF bulk form arrangement, duplication and detection. Each format retains its browser session, existing save pipeline and native history. Multi-document workflows stay on the separate second-phase list.

Word completes its initial document open before polling for Agent commands. A cold-start regression queues a staged file while startup is pending and verifies the mounted text and the first acknowledged revision.

Sheets waits for a file selected during startup before applying queued edits. The packaged-host regression holds the file read until the blank workbook has mounted, then verifies the selected file in the acknowledgement, native Undo and Redo, and the edited cell in the saved workbook.
