# PPTX community renderer capability inventory

## December 3 migration-start review, completed December 8

Inspect and edit native DiagramML nodes, hierarchy, layout and palette in the mounted slide. Shared diagram parts are isolated on edit. Foreign layouts with a usable cached drawing can retain their layout during text edits. The current catalog contains 95 Agent operations and 1 internal routes. [Per-format migration and boundaries](upstream-2026-12-pptx.md)

## Earlier inventory

- Extraction baseline: `genspark-ai/genoffice@dc4d7e5927864498913b7ba42d0da06cc7cf628e`
- Selectively reviewed PPTX source: `genspark-ai/genoffice@f2c3d0879df29622d5a447935d2b4aeac033544d`
- Governing decisions: [ADR 0003](../adr/0003-complete-community-renderers-and-mcp-parity.md), [ADR 0004](../adr/0004-format-owned-operation-registries.md), and [ADR 0005](../adr/0005-reproducible-release-evidence-gate.md)
- Evidence date: 2026-09-06
- Capability status: applicable non-AI PPTX-native work in the reviewed range is integrated; functional checks pass; release readiness remains fail-closed until source-current evidence is recaptured.

## Source disposition

The reviewed candidate expands `apps/slides/src/renderer` to 205 paths. Path count is provenance
evidence rather than a completion metric: the candidate also contains AI panels, Agent layouts,
provider lifecycle code, desktop font download/catalog behavior, and generated-page assets that are
outside the product boundary. This migration selectively admits the native presentation engine,
renderer, editor controls, and localized UI required by the mounted browser editor. It does not move
the extraction baseline or create a merge parent.

The retained and adapted source-current areas are:

- `packages/pptx-engine/src`: OOXML parse/generate, chart and ChartEx, diagram hierarchy,
  SmartArt fallback, embedded-font discovery, theme/default-text inheritance, group/picture/table
  editing, relationship cleanup, WordArt/effect properties, and stable object identity;
- `packages/pptx-render/src`: chart geometry, pattern and group fills, DrawingML effects, scene 3D,
  preset/custom geometry, text layout, vertical/warped text, RTL, and image effects;
- `apps/slides/src/renderer`: canvas/text/table interaction, format/background panes, shape gallery,
  color history, chart gallery, print HTML, embedded-font registration, keyboard and wheel navigation,
  the shared Save/Save As serialization queue, and the split 19-locale application/Ribbon/pane catalogs;
- TandemFolio-owned `renderer/host` and `renderer/operations`: browser-safe package ownership,
  typed MCP validation and dispatch, monotonic revision, native history, recovery, and save/reopen.

Explicitly excluded source includes `renderer/ai/**`, AI layout audit and generation tools, Agent-run
lifecycle code, account/provider/telemetry code, Electron main/preload/IPC, desktop font download
services, generated-page temporary files, and `ee/`. The desktop `PrintDialog` is not imported;
the mounted browser renderer already exposes equivalent native page, handout, and notes layouts
through its format-owned print path.

## Integrated native capabilities

| Capability group                  | Source-current behavior retained in the mounted editor                                                                                                                                                                                                                   |
| --------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| OOXML and round trip              | Relationship-safe deletion, unknown-part preservation, theme override/default text style inheritance, explicit-off run properties, paragraph tabs, symbol fonts, background inheritance, hidden shapes, placeholder picture geometry, group fills, and resource cleanup. |
| Charts                            | ChartEx parsing and fallback, sparse caches, category/axis/legend fidelity, line and marker styles, data-label placement, richer chart rendering, and native `bar3D`/`pie3D` insertion and update.                                                                       |
| SmartArt and diagrams             | Diagram hierarchy parsing, stable identity, fallback rendering, group-child editing, and preservation of unsupported diagram payloads on save.                                                                                                                           |
| Shapes, WordArt, and 3D           | Preset/custom geometry, adjustment handles, shape conversion, pattern/gradient/picture fills, complete line caps/joins/compound/gradient settings, shadow/glow/reflection/soft-edge effects, scene 3D, bevels, and WordArt text effects.                                 |
| Text and RTL                      | Horizontal, stacked, vertical, 270-degree, and WordArt vertical modes; wrap/autofit/insets; highlights; warped text; East Asian and Korean font classification; RTL paragraphs and RTL table direction; explicit formatting preservation during edits.                   |
| Tables and interaction            | Rotated/flipped table cell hit testing, RTL resize direction, native table-style RTL flag, robust selection/drag transforms, centered rotation pivots, and one-history-unit adjustment drags.                                                                            |
| Pictures and media                | Source-rectangle inset crop fidelity, blip effects, image-fill tile/stretch details, placeholder geometry, embedded media/3D preservation, and relationship cleanup after replacement or deletion.                                                                       |
| Fonts                             | Shared Carlito metric fallbacks load lazily through the host font asset bridge, while embedded OOXML font faces are discovered and registered through browser `FontFace` before first render; missing or malformed faces fail soft.                                      |
| Background, print, and navigation | Solid, gradient, image, reset, and hide-master-graphics background actions; printable slide/handout/notes HTML; current-slide presentation shortcut; bounded wheel page flipping; and live deck refresh in an open audience window.                                      |
| Localized editor UI               | Source-current format panes, background pane, shape and chart galleries, color controls, and application/Ribbon/pane strings across the retained 19 locales.                                                                                                             |

## Typed mutation parity

PPTX now owns 84 serializable/executable descriptors: 83 Agent-visible operations and internal
`pptx.document.load_staged`. Seven new routes expose source-current mutations through the same
`OpenedPptx`, renderer refresh, history, recovery, and save seam:

- `pptx.slide.set_background_gradient`
- `pptx.slide.set_background_image`
- `pptx.slide.reset_background`
- `pptx.slide.set_background_graphics_hidden`
- `pptx.object.set_effects`
- `pptx.object.set_geometry`
- `pptx.text.set_body_properties`

Existing routes were widened without aliases: object fill accepts alpha, complete gradients and path
focus; stroke accepts alpha, gradient, caps, joins and compound lines; paragraph and table style
accept RTL; chart add/update accept `bar3D` and `pie3D`. Preview adjustment drags coalesce into one
native undo unit. UI gestures and Agent commands therefore converge on the same document state and
saved OOXML bytes.

## Verification

- `@genoffice/pptx-engine`: 81 test files / 836 passing tests; typecheck passes.
- `@genoffice/pptx-render`: 10 test files / 245 passing tests; typecheck passes.
- `@genoffice/slides`: 21 test files / 266 passing tests; typecheck passes.
- Integration coverage opens real fixtures through `BrowserPresentation`, dispatches the new typed
  operations, verifies native Undo/Redo and monotonic revisions, saves, reopens, and checks the
  resulting geometry, effects, text-body, and background state.
- The December Manifest contains 376 operations: 103 DOCX, 27 Markdown, 126 XLSX, 84 PPTX, and 36
  PDF. Registry descriptors, handlers, and retained-producer mappings have no missing entry.
- AI/Electron dependency scans remain empty for the admitted PPTX product graph.

The previous release projection predates these source changes. `ready` must remain false until the
five-format source-current performance, visual, packaged-host, license, and smoke evidence is
recaptured and approved; functional and round-trip tests do not replace that gate.

## December 2026 selective chart updates

The mounted chart dialog and the existing `pptx.chart.add` and `pptx.chart.update` operations now write the embedded XLSX used by PowerPoint's **Edit Data** command. For newly created charts, categories occupy column A, series occupy subsequent columns, and scatter charts use numeric X coordinates. Changing the chart title preserves the existing workbook bytes and source references. Editing data updates the mapped range, protects unaddressed cells and other worksheets, and isolates shared sources. A range expansion that would replace an unrelated occupied cell is rejected. Editing data upgrades cache-only charts and can convert linked or OLE sources into a local workbook. Updating one chart preserves workbooks still referenced elsewhere. Removing the last owning chart collects its workbook. Imported-chart conversion retains the existing explicit simplification choice. Chart date labels now follow the source chart's 1904 or 1900 date system. [Editable chart workbooks](https://github.com/genspark-ai/genoffice/pull/2090) · [1904 chart dates](https://github.com/genspark-ai/genoffice/pull/461)

Edit Data also follows structured table columns and local OFFSET, INDEX and INDIRECT sources. Chart edits leave the source formula in place and check that its target cells still match after the data changes. [Reference support and validation](upstream-2026-12-pptx.md#内嵌表格与动态图表引用)

Data edits follow one-dimensional unions, cross-sheet ranges and absolute defined names. The local sheet scope takes precedence for a qualified name. Blank data points remain gaps through both editing paths. [Native source references and limits](upstream-2026-12-pptx.md#多区域及命名图表数据)

`packages/pptx-engine/tests/chart-workbook.test.ts` verifies saved PPTX relationships, workbook cells, legacy charts, link replacement, ownership and deletion. `packages/pptx-engine/tests/chart.test.ts` covers both date epochs. `apps/slides/tests/browser-operation-integration.test.ts` verifies that native Undo and Redo restore the embedded data written by the mounted registry operations.

## Motion path editing

The Animations tab and pane share the displayed path with the mounted slide. An author can translate a path, drag vertices and cubic controls, or insert a point into a segment. The typed animation list and targeted path edit use the same presentation and native history. [Supported paths and verification](upstream-2026-12-pptx.md#运动路径手柄)

## Native 3D model views

Insert a GLB 2.0 file from the Insert ribbon. Drag the selected model’s center handle, choose a predefined view in the 3D Model tab, or set all three angles through MCP. A committed turn updates the PowerPoint model and its picture preview in the same undo entry. A valid GLB stored by an older build becomes a native model on its first turn. Textual glTF keeps its existing embedded-file and poster representation. [File behavior and tests](upstream-2026-12-pptx.md#原生-3d-模型与视图)

## December 2026 slide page settings

Design → Slide Size offers widescreen, standard, A4 (210 × 297 mm) and A3 (297 × 420 mm). Choosing a preset keeps the current orientation. Landscape and Portrait swap the existing dimensions, including custom dimensions. The custom dialog accepts mm, cm and inches, preserves untouched dimensions when switching units, and enforces the PPTX limit of 1–56 inches per side. All 19 ribbon locales have the new labels. [Upstream page settings #2199](https://github.com/genspark-ai/genoffice/pull/2199)

The renderer and the existing typed `pptx.slide.set_size` operation share the mounted presentation and its undo history. The operation accepts integer `widthEmu` and `heightEmu` between 914,400 and 51,206,400 inclusive. `apps/slides/tests/page-settings-integration.test.ts` checks exact saved and reopened dimensions, undo/redo, reselecting the current size and refusal of oversized pages. `apps/slides/tests/slide-size-dialog.test.ts` covers custom input, units and rounding. The existing engine tests cover content scaling on slides, layouts and masters.

The packaged Chromium chart test opens the saved PPTX in the same iframe, discovers the reopened chart, and checks its series against the embedded worksheet.

## December 2026 printed handouts

File → Print offers 4 slides per sheet in a 2 × 2 grid and 9 slides per sheet in a 3 × 3 grid. Grid handouts can fill each row first (horizontal) or each column first (vertical). The last sheet keeps its grid when partially filled. The browser print frame uses the shared handout HTML builder; full-page slides and speaker notes retain their existing printing paths. [Upstream handouts #2533](https://github.com/genspark-ai/genoffice/pull/2533)

The `pptx.document.open_print_dialog` view operation opens the same settings, optionally preselecting `layout` and `order`. It returns `{ opened: true }` once the mounted editor receives the request. Only the user's Print button prepares the visible slides and opens the system print dialog. Opening and cancelling preserve the document and native undo history. `apps/slides/tests/print-html.test.ts` covers sheet geometry and pagination. `apps/slides/tests/browser-operation-integration.test.ts` covers the isolated print frame, preselection, validation and absence of an automatic print.

The selection context menu and `pptx.object.copy_as_image` write a transparent PNG to the system clipboard. The PPTX resource requests clipboard-write permission from its host. In master view, `pptx.master.object.add` inserts text boxes, shapes and connectors into the named master or layout with ordinary presentation Undo and Save. [December round trips](upstream-2026-12-pptx.md)

Table Design and `pptx.table.set_style` share native style IDs, all six row/column region flags and presentation history. Applying an ID preserves direct cell formatting. Package and mounted-host coverage includes saving after Agent redo. [Native table styles](upstream-2026-12-pptx.md#native-table-styles)

## Slide narration

Slide Show → Record captures microphone audio and slide timings from the start or current page. The presenter can pause, resume, discard, keep, or clear recordings. The standalone slideshow plays embedded narration and follows saved slide timings. Typed `pptx.narration.get`, `pptx.narration.set` and `pptx.narration.clear` share the same presentation and history. [Native storage and format scope](upstream-2026-12-pptx.md#逐页旁白)

## Native equations

The Insert ribbon and `pptx.equation.insert` create native equations in a new text box or inside existing text. The equation list supplies stable-in-session object addresses for `pptx.equation.update`, including table cells and direct grouped text. The rendered math and its baseline are shared by the canvas, thumbnails and slideshow. Native Undo/Redo, Office Math in the saved package and compatibility text have independent checks. [Scope and evidence](upstream-2026-12-pptx.md#原生数学公式)
