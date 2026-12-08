# XLSX upstream review, December 2026

The upstream interval from `f2c3d087` to `91a9ae18` contains 1,477 commits. Of these, 312 touch `apps/sheets` or `packages/xlsx-gateway`, including snapshot imports and changes shared with the desktop shell. The local format owns its browser gateway in `apps/sheets/src/gateway`. This is a selective behavior review. The count is reproducible with `git rev-list --count f2c3d087..91a9ae18 -- apps/sheets packages/xlsx-gateway`. The [existing capability inventory](xlsx-capability-inventory.md) records the other implemented controls and MCP operations.

## Workbook changes verified in this pass

| Behavior | Upstream | Local entry and evidence |
| --- | --- | --- |
| Select Data on native bar/line combination charts edits the name, values, references, plot family and primary/secondary axis of each series. | [#2223](https://github.com/genspark-ai/genoffice/pull/2223), `43e09bf1`. | The chart ribbon and `xlsx.chart.set_series` use the mounted chart and workbook history. `xlsx-chart.test.ts` checks original point/label indexes, group settings and axis references. A change that would drop an unmodelled plot extension is rejected. |
| PivotTables support all 14 non-default value displays in the dialog and the typed add/update operations. They include item differences and percentages, percentages of a parent row, column or selected field, running totals, ranking, and Index. | [#2225](https://github.com/genspark-ai/genoffice/pull/2225), `29b3eaf2`; earlier modes in [#1911](https://github.com/genspark-ai/genoffice/pull/1911), `b08e2ebf`. | `pivot-show-values-as.test.ts` covers creation, reopening and recomputation, nested groups, totals, zero denominators and ties. Known Office 2010 display modes use the native [data-field extension](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aafe627a-ed81-4c50-98ef-78084230b952). |
| Adding an Excel table to a worksheet with an extension inside a conditional-formatting rule keeps the table registration directly under the worksheet. | [#2511](https://github.com/genspark-ai/genoffice/pull/2511) | `xlsx.table.add`, `xlsx-table-add.test.ts`. The test inspects the ZIP mutation and retains both the nested and worksheet-level extension bodies. |
| Editing a cell style in a Hancom workbook retains whole markup-compatibility branches and the existing font, format and differential-style indexes. New cell styles derive from the fallback record. | [#2530](https://github.com/genspark-ai/genoffice/pull/2530) | Browser workbook style catalog and XLSX copy-on-write gateway, `style-alternate-content-roundtrip.test.ts`. The tests check untouched package members and the original records in the saved stylesheet. |
| Setting a font explicitly on a theme-derived cell removes the inherited font selection from the new record. The original font stays theme-linked. | [#2046](https://github.com/genspark-ai/genoffice/pull/2046) | `xlsx.range.set_text_style`, `style-font-family.test.ts`. |
| CSV import preserves explicitly quoted empty rows, respects quoted multiline fields and Excel separator declarations, keeps unstructured single-column notes together, normalizes quoted CR/CRLF, and reads BOM-less UTF-16 in either byte order. | [#275](https://github.com/genspark-ai/genoffice/pull/275) · [#323](https://github.com/genspark-ai/genoffice/pull/323) · [#351](https://github.com/genspark-ai/genoffice/pull/351) · [#438](https://github.com/genspark-ai/genoffice/pull/438) · [#1177](https://github.com/genspark-ai/genoffice/pull/1177) · [#1647](https://github.com/genspark-ai/genoffice/pull/1647) · [#3003](https://github.com/genspark-ai/genoffice/pull/3003) | Data → From Text/CSV and the gateway use the same decoder/parser. `csv-import.test.ts` checks grid values and the dimension of the generated worksheet. |
| Ordinary bar, column, line and area charts include negative source values in their numeric axes. Bars extend from zero. Fine explicit intervals receive their intermediate ticks, and empty or nonfinite data receives finite axis bounds. | [#1854](https://github.com/genspark-ai/genoffice/pull/1854) · [#1301](https://github.com/genspark-ai/genoffice/pull/1301) · [#3001](https://github.com/genspark-ai/genoffice/pull/3001) | `WorkbookVisuals.tsx`, `chart-visual-negative-axis.test.ts`, `chart-state-edit.test.ts`. Stacked charts retain their existing treatment of negative segments. |
| Data validation in the Excel 1900 date system writes serials 1–59 at the correct offset. Invalid dates and clock values remain as entered. Years earlier than 1900 are rejected before serialization. | [#504](https://github.com/genspark-ai/genoffice/pull/504) · [#1302](https://github.com/genspark-ai/genoffice/pull/1302) · [#1646](https://github.com/genspark-ai/genoffice/pull/1646) | Existing comparison-validation operations and `xlsx-dv.test.ts`. |
| Cross-sheet list, custom and comparison validation writes Excel's registered x14 extension and restores its formulas in the browser. Changing or clearing a rule retains sibling extensions. Older misplaced entries are read before a rewrite. | [#2224](https://github.com/genspark-ai/genoffice/pull/2224) | Existing validation operations, `dv-x14-write.test.ts`, `xlsx-dv.test.ts`, and two browser-package round trips in `browser-workbook.test.ts`. |
| Flash Fill recognizes fields wider than six columns and stops at a gap or 64 source columns. The streamed-sheet check runs before each read. | [#2630](https://github.com/genspark-ai/genoffice/pull/2630) | `xlsx.range.flash_fill`, `flash-fill.test.ts`, and a seven-column operation test in `operation-registry.test.ts`. |
| The native month timeline saves its control, range, drawing, defined name and cache, and restores the binding after reopening. Creation allocates a separate same-source PivotCache and serializes its date members. Editing a month range preserves foreign view attributes. Removing the timeline preserves the source PivotTable and x14 slicers. The picker, typed range, restored members and dedicated cache use the workbook’s 1900 or 1904 date system. | The upstream month UI and slicer save work are [#2226](https://github.com/genspark-ai/genoffice/pull/2226) and [#2520](https://github.com/genspark-ai/genoffice/pull/2520). Its new x15 writer is local. Microsoft specifies the [separate caches](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d49705e6-4e25-4573-9b14-6b666a6e0bb1), [cache state](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aa9bf132-1afa-4ce9-b3d2-e6dc00e48fde), and [drawing](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/87d98951-a5f0-4214-a48b-632eb60cc482). | `xlsx.pivot.set_timeline`, `xlsx-timeline.ts`, `browser-slicer-roundtrip.test.ts`. Native worksheet reports support the timeline periods and report connections described below. Saved OLAP slicers support the offline inspection described below. |
| Newly created report filters write their typed shared members, records and page-axis items before any slicer or timeline filters the pivot. | Local regression found while verifying [#2226](https://github.com/genspark-ai/genoffice/pull/2226). | `xlsx-pivot-add.test.ts` reopens a generated package with blank and numeric page-field values and checks the cache indexes. |
| Row/column insertions and deletions preserve shared formulas when Excel's original master or its range moves. Sorting through the mounted sheet translates formula references, preserves followers outside the sort, and supports undo. Style-only edits leave the original shared formula or rich text in the cell. | [#2513](https://github.com/genspark-ai/genoffice/pull/2513) · [#2514](https://github.com/genspark-ai/genoffice/pull/2514) · [#2524](https://github.com/genspark-ai/genoffice/pull/2524) | `xlsx-structure.ts`, `sort-formula-refs.ts`, and the browser workbook gateway. Tests cover edge, interior and cross-sheet shifts, native sorts and byte-preserving saves. |
| Print areas and repeating print titles use each worksheet's final name, including names that need quoting, chained renames and swaps. The gateway rejects an ambiguous combined edit when a new sheet takes the edited sheet's original name. | [#2531](https://github.com/genspark-ai/genoffice/pull/2531) | `xlsx-print-area-rename.test.ts` and `xlsx-sheet-name-reuse.test.ts` exercise thirteen saved-package and rejection cases. |
| Clearing a linked data bar removes the matching x14 rule and its base rule. Sibling extensions survive, including rules on the same range. | [#2537](https://github.com/genspark-ai/genoffice/pull/2537) | `xlsx-cf.test.ts` checks registered link IDs, a namespace declared on an ancestor, pruning of empty wrappers and retention of foreign extensions. |
| Home → Format as Table changes the existing named table that contains the selection. The same session accepts `xlsx.table.set_style` with a worksheet, table name and one of the six gallery styles. Undo restores a custom input style. Saving changes the table part's style name and keeps its stripe settings, other tables and unrelated parts. | [#2164](https://github.com/genspark-ai/genoffice/pull/2164) | `table-restyle.test.ts`, `browser-workbook.test.ts` and the native-table case in `tests/visual/xlsx-community.spec.ts`. |
| Cell fonts and individual rich text runs keep their double underline after saving and reopening. Changing a different run preserves the double underline, family, color and vertical alignment of the retained runs. The same renderer displays and captures the underline for native editing and undo. When a style change replays unchanged rich text, the original run markup and shared-string reference survive exactly. | [#2914](https://github.com/genspark-ai/genoffice/pull/2914) · [#2917](https://github.com/genspark-ai/genoffice/pull/2917) | Existing `xlsx.range.set_text_style` accepts `underline: "double"`. `browser-workbook.test.ts` checks shared and inline runs; `rich-vertalign.test.ts` checks the edit journal. The visual text-style case exercises the same mounted undo stack. |

The December working tree already contained native PivotChart persistence, x14 slicer persistence, x15 timeline preservation, Excel table-filter persistence, PivotTable standard deviations and variances, and preservation of long numeric identifiers on CSV import. The [prior December review](upstream-review-2026-12-03.md) and the [format inventory](xlsx-capability-inventory.md) give their upstream and round-trip evidence.

Editing a worksheet note preserves the existing VML picture fill, size, anchor and image relationship when the workbook is saved. Adding a note creates a distinct shape ID alongside imported controls. Deleting a note removes its shape. A new or imported note whose body starts with a label and a colon keeps its full text. The editor recovers an imported author from the installed note ID and the original author string. `xlsx-notes.test.ts` covers the browser workbook save/reopen path and the Univer note model. [#2053](https://github.com/genspark-ai/genoffice/pull/2053) · [#1473](https://github.com/genspark-ai/genoffice/pull/1473)

## Remaining upstream work

| Area | Comparison with this browser renderer | Upstream |
| --- | --- | --- |
| Formula calculation | GROUPBY, PIVOTBY, the three Excel regex functions and PERCENTOF calculate in the mounted workbook and save their results. Advanced hierarchical aggregation options and PCRE2-only syntax remain outside the verified subset. | [#2755](https://github.com/genspark-ai/genoffice/pull/2755) · [#2720](https://github.com/genspark-ai/genoffice/pull/2720) |
| What-if analysis | The browser includes Goal Seek. The upstream one- and two-variable data table writes sampled results as static values and needs a shared fill/undo operation. | [#2229](https://github.com/genspark-ai/genoffice/pull/2229) |
| External data | Upstream enumerates query connections, refreshes queries, and lists, updates or breaks external workbook links. Local workbook access and target selection need browser-owned routes for these actions. | [#2345](https://github.com/genspark-ai/genoffice/pull/2345) · [#2363](https://github.com/genspark-ai/genoffice/pull/2363) · [#2343](https://github.com/genspark-ai/genoffice/pull/2343) · [#2350](https://github.com/genspark-ai/genoffice/pull/2350) |
| Protection and review | Review now checks US English offline and can correct cells through native Undo. Encrypted workbook opening/re-encryption and per-range passwords remain open. | [#2136](https://github.com/genspark-ai/genoffice/pull/2136) · [#2202](https://github.com/genspark-ai/genoffice/pull/2202) · [#2227](https://github.com/genspark-ai/genoffice/pull/2227) |
| Embedded assets | Local note pictures and in-cell pictures now support creation, replacement, removal and native package persistence. Other image placements are separate operations. | [#2050](https://github.com/genspark-ai/genoffice/pull/2050) · [#2165](https://github.com/genspark-ai/genoffice/pull/2165) · [#2166](https://github.com/genspark-ai/genoffice/pull/2166) |
| Table design | Home can apply workbook-defined styles and all 60 built-in choices to existing or new tables. Authoring a style definition and the remaining contextual Table Design controls are separate work. | [#2164](https://github.com/genspark-ai/genoffice/pull/2164) |
| Large or legacy imports | Streaming delimited input with progress/cancellation and conversion of legacy XLS/SpreadsheetML or ODS have different loading pipelines. The current Data ribbon import keeps its existing workbook-size guards. | [#2538](https://github.com/genspark-ai/genoffice/pull/2538) · [#2545](https://github.com/genspark-ai/genoffice/pull/2545) · [#2302](https://github.com/genspark-ai/genoffice/pull/2302) · [#2044](https://github.com/genspark-ai/genoffice/pull/2044) · [#1982](https://github.com/genspark-ai/genoffice/pull/1982) |

Electron desktop integrations, Windows-specific clipboard formats, native sidecar process lifecycle, the CLI and product AI/account behavior belong to other upstream delivery surfaces. This review uses the retained browser workbook, its existing controls and its typed format operations. A generated native month-timeline workbook with a page-filter field passed XML parsing of all 18 XML parts and opened in the bundled LibreOffice headless converter, which produced a PDF. These checks cover package readability. Microsoft Excel desktop timeline interaction remains unverified.

The earlier Sheets workspace run (`npm run test -w @genoffice/sheets -- --maxWorkers=4`) passed 2,123 tests across 186 files. One optional LibreOffice compatibility test was skipped because its binary locator did not find the bundled converter. Rerunning that same test with the bundled binary path in a temporary copy passed: LibreOffice rewrote the spreadsheet and retained both its PivotTable and cache parts. `npm run typecheck -w @genoffice/sheets` also passed.

The mounted browser also passed the two final fidelity cases. The text-style route and toolbar undo/redo preserved both the original rich runs and the saved double-underlined cell font. The PivotChart/slicer/timeline case used a 1904 workbook with serials 44196 and 44227, selected February, verified native cache dates of 2025-01-01 and 2025-02-01, and restored the selection after reopening.

The mounted workbook's combination-chart test edits one of three series, undoes and redoes the change, edits the series through MCP and inspects the saved bar/line groups and both axes. It reopens the downloaded XLSX and checks the placements in the Select Data dialog. The supported combinations consist of bar and line series on up to two value axes. A two-level category cache survives a neighboring rename, and a data-point fill stays scoped to that point. Changing a multi-level category range into a single vector is rejected. Mixed scatter or bubble plots and 3D plots remain outside this authoring path.

The PivotTable test creates Difference From via MCP, updates the same file-backed pivot to descending rank, saves after undo, repeats with redo and verifies the x14 part and worksheet ranks. After reopening, the dialog changes the display to percent difference against another named item. Layout editing on pivots carrying pre-existing calculated fields, report filters or grouping follows the existing restrictions. Eight modes require a row or column base field. Three of those also require a concrete item. Previous/next relative item sentinels leave recalculation disabled. Parent-row and parent-column percentages use the previous level of the same axis. At its top level this is the axis total. With no dimensions on that axis a nonzero aggregate contributes 100%; a zero denominator produces a blank. Index uses the grand, row and column totals and defaults to General.

The final Sheets run passed all 2,216 tests across 190 files, including the LibreOffice compatibility test. TypeScript checking and the Vite production build passed. Three Chromium host cases passed against the final renderer bundle: native PivotChart with slicer and timeline, combination-chart Select Data, and PivotTable value display with undo and save/reopen. The combination-chart package regression also checks preservation of Excel's multi-level category cache and a point-specific fill. Microsoft Excel desktop was not exercised for these three authoring flows.

### December 3 range reads

The December 3 browser adapter stored materialized cells in its format-owned address map. For reads through the existing adapter, a small window now uses direct address lookups. A wide rectangle over a sparse sheet visits stored cells. The indexed row bound comes from the opened sheet metadata. Absolute imported cell references resolve in both read modes. A regression visits overlapping windows at `XFD1048576` in a 16,001-cell workbook and compares the work to one full data-range read. The workbook and its Univer history retain their existing authority. The December 4 follow-up below adapts deferred shared strings and worksheet indexing to the browser. The native printer duplex option is supplied by the browser’s system print dialog. [Upstream large-workbook change](https://github.com/genspark-ai/genoffice/pull/2757) · [Desktop print request](https://github.com/genspark-ai/genoffice/pull/3048)

### December 4 workbook opening and cross-sheet formulas

The browser validates the ZIP, retains the worksheet XML and builds an address directory in batches that yield to the editor. Small reads materialize the requested cells from 128-row pages. The cache holds up to eight pages per sheet. A shared-string lookup scans only through the necessary ordinal and decodes rich runs when read. Empty entries retain their ordinals, and phonetic guides stay separate from the displayed text. Typed writes and structural undo snapshots use the same source plus edited cells. Saving an absolute, lowercase or single-quoted imported address updates its original cell.

In a large workbook the visible sheet can recalculate static cross-sheet references within the existing cell budget. An unrelated sheet with a dynamic reference can keep its cached values. Installation waits for the required ranges, then rechecks the session and pending structural edits before applying cells to Univer. Unsupported dynamic dependencies and over-budget sheets retain the existing cached-value behavior. The formula list reports truncation beyond the protocol limit of 100,000 entries. Later cells can still be read directly, as verified with 100,001 formulas.

The adapter regression opens the first sheet of a workbook with 16,000 rich cells on a second sheet and reads a formula at `XFD1048576`. The Chromium regression edits a precedent through `xlsx.range.set_values`, observes the visible result change from 5 to 10, undoes to 5, redoes to 10, saves and reopens. The downloaded XLSX retains the original formula and stores the recalculated numeric cache 10. An independent openpyxl data-only read returned 10, and LibreOfficeDev saved the same file with its formula and cached 10 intact. The unedited archive worksheet with data at row 80,000 has identical XML after saving. The existing save payload carries changed scalar results within its 10,000-entry budget. The browser writer preserves the formula, cell style, extension children and the workbook’s selected calculation mode. A calculated empty string retains its native string result type. Browser opening still validates the whole package and builds its directory in memory before exposing the editable file. The native disk-backed reader, background worker queue and preview during ZIP loading remain specific to the upstream desktop backend. [Upstream large-workbook change](https://github.com/genspark-ai/genoffice/pull/2757)

### 时间线粒度与筛选保存

上游本轮的日期控件按月筛选。本地在既有工作簿历史和 x15 保存路径上增加年、季度和日。打开按季显示、只选中闰日的文件，切换到按年查看后，透视表仍只包含闰日成员。保存会分别写入显示粒度和选择粒度，单独切换视图时保留原生缓存以及控件的自定义样式。横跨年份的范围使用首尾均包含的日历日期。较长的日期轴按页浏览。

界面和 `xlsx.pivot.set_timeline` 共用当前工作簿。参数示例为 `level: "quarter", startPeriod: "2024-Q4", endPeriod: "2025-Q1"`。按日使用 `YYYY-MM-DD`。已有的 `startMonth` 与 `endMonth` 用法继续有效。一个透视表同时有地区切片器和日期时间线时，各字段的筛选独立保存。后续的跨表共享见下方报表连接记录。[上游月份面板](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/src/renderer/TimelinePanel.tsx) · [Microsoft x15 时间线视图属性](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0d578770-103b-4d74-8920-6636997b6424) · [原生筛选日期](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ffb2144-d867-4acf-ac8e-142cebc4d238)

保存会同时更新透视表的可见行列、合计和输出范围。取消筛选后，透视表能重新占用原先只有样式的空格。相邻单元格中的公式即使尚无缓存结果，也会受到已有内容检查的保护。

12 月 4 日通过 XLSX 的 2,232 项测试。打包版 Chromium 用 1904 日期系统的样本同时操作地区切片器和日期时间线，经 MCP 选中 2 月 1 日后，从界面切换季度、选择整季并撤销。保存重开仍只选中这一天，恢复地区后再次保存也得到正确的明细行和合计。测试全程沿用同一编辑器，并直接读取各次下载的 OOXML。这组时间线样本尚未在桌面 Microsoft Excel 中实测。

### 跨工作表的报表连接

原生切片器会按工作表编号和透视表名称恢复每个报表连接。共用缓存的第三张报表只有在连接名单中才会被筛选。每张报表自行把选中项映射为本表的成员索引，因此成员显示顺序可以不同。对于时间线，使用同一工作表数据范围的两张透视表可以有各自的缓存，筛选按每张报表中的实际日期生效。[切片器与缓存](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2a393f85-21f9-4a27-a2b7-4867223f4b9a) · [时间线与缓存](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d49705e6-4e25-4573-9b14-6b666a6e0bb1)

在控件的「报表连接」里勾选报表，或通过 `xlsx.pivot.set_slicer`、`xlsx.pivot.set_timeline` 提交完整的 `connectedPivotIds`。连接新报表会应用当前筛选，断开连接会保留当时的结果，之后可单独筛选。现有工作簿的控件位置、名称和文件部件保持原有身份。一次撤销会恢复每张报表在操作前各自的筛选，重做和保存沿用同一编辑器。

12 月 4 日在打包版 Chromium 中，用同一份三报表工作簿从界面连接地区切片器，经第二张报表的 MCP 入口选择 South，再用时间线选中闰日。保存重开后两个控件分别连接 Sales 与 Branch、Sales 与 Separate。独立读取下载文件时，openpyxl 识别了两张工作表、三张透视表和共享的缓存编号，Branch 的合计为 20。另用 XML 解析器核对了 33 个 XML 和关系部件，以及两张原生连接名单。openpyxl 仅读取，桌面 Microsoft Excel 尚未实测。

XLSX 的 2,244 项测试、MCP 的 330 项专项测试及两个打包宿主场景通过。回归覆盖清除筛选时各报表成员数不同、工作表名称大小写和绝对引用等价，以及第二张报表拒绝写入时恢复第一张并允许重试。

### 离线读取 OLAP 切片器

打开带外部多维数据源的工作簿时，工作表按控件当前显示的层级列出文件中实际缓存的成员，区分无数据成员，并显示已选成员及其上级。显示数和总数分开统计。样本中的 City 层级声明有 1,002 个成员，本地缓存只有第 1000、1001 号成员 Montréal 和 Toronto。上游在解析时跳过这类缓存，离线读取和同部件保存保真由本地实现。[上游切片器读取](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/xlsx-gateway/src/gateway/xlsx-slicer.ts#L1456) · [控件层级](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/03ec9cc4-ffa9-4646-b4a8-8343bbe076d0) · [缓存区间](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e6d2f81b-73e1-49dd-b405-68891772578e)

MCP 的 `selection.pivotControls` 提供最多 16 项预览。`xlsx.pivot.read_olap_slicer` 可按成员或选择分页，默认每页 32 项，最多 100 项。此操作只读。12 月 7 日的打包宿主测试从两个入口读取同一控件，在查询之间修改 K9，验证一次撤销和重做，并保存重开。原生层级缓存、已有工作表视图及外部连接得到保留，测试没有观察到访问该连接的请求。普通切片器与多维切片器共用一个视图文件时，另有包级回归覆盖相邻控件修改和删除。外部数据刷新、写回和重新计算需要数据源服务，属于独立能力。

### 混合图表的系列与坐标轴

柱形、标准面积和折线系列可以共用分类轴。在「选择数据」里可更改系列类型和主次轴；对应的 MCP 操作是 `xlsx.chart.set_series`。在同一次保存前先重排系列、再改名或颜色，会跟随对话框里的系列。此项在上游柱线组合功能上增加了面积系列。[上游柱线组合图 #2223](https://github.com/genspark-ai/genoffice/pull/2223)

对于导入的柱形加散点组合，「编辑图表」和 `xlsx.chart.update` 的 `series` 参数可修改已有系列。序号从 0 开始。柱形使用分类及值，散点使用数值 X、Y。更新一个向量时可指定工作表引用及缓存值；只提交值会把该向量改为常量。相邻向量的引用、原生标记和坐标轴保留。工作表来源被修改后，连续两次刷新都保留绑定。气泡图的 X、Y 局部写入保留原生气泡大小和数值格式，有文件部件级回归。对于已有 XY、气泡、三维和数据透视图，此次验收范围不包含重新组合图形类型。

12 月 7 日，打包 Chromium 验证了新建的三系列组合及导入的柱形加散点组合，覆盖界面、MCP、撤销、重做和保存重开。原生文件中 Actual 在主轴，Plan 与 Rate 共享次轴。LibreOfficeDev 另存三系列文件后也保留了这两组轴与三组数据。openpyxl 3.1.5 读出另一个样本中的柱形引用和数值 12，以及三个散点 (0.5, −2)、(1.5, 3)、(6.5, 1) 和菱形标记。LibreOfficeDev 另存这个柱形加散点样本时输出了空的散点组；该软件的这条往返存在兼容性限制。桌面 Microsoft Excel 尚未实测。

### 大工作簿的动态引用与公式清单

12 月 7 日，当前页可加载 `INDIRECT` 中写明的本地 A1 地址，以及 `OFFSET` 在给定基准和整数偏移量、宽高后得到的实际区域。支持带空格、逗号的工作表名及绝对引用。公式原文仍交给当前 Univer 工作簿计算。打包 Chromium 对普通跨表引用和这两种动态引用分别验证了修改 5 → 10、撤销到 5、重做到 10、保存和重开。openpyxl 3.1.5 分别读到了三份文件的公式原文及数值缓存 10，未编辑工作表的 XML 保持一致。

`xlsx.formula.list` 按行、列顺序读取指定工作表的当前公式。默认返回 32 项，最多 100 项。把返回的 `nextAfter` 原样作为下一页的 `after`，到末页时返回 `null`。查询可看见尚未保存的编辑、清除、撤销和行插入，不需要切换活动工作表。打包测试从 A1 和 B1 翻到 D80000，核对编辑和保存重开，又在插入一行后读到更新的公式、地址和 D80001。浏览器索引另用 100,001 条公式验证了末页。删除行列时会分批检查公式引用。上游提供大工作簿及公式依赖基础，按地址分页和现有 MCP 适配为本地实现。[上游大工作簿改动](https://github.com/genspark-ai/genoffice/pull/2757)

单元格中的地址也可以变更。对 `INDIRECT(C1)` 和 `OFFSET(基准,C1,0)`，浏览器在原有 50,000 个单元格预算内读取整个工作簿实际存有内容或格式的位置，空白矩形不会全部展开。只有输入和公式可以完整装入时才启用这条实时计算路径。宿主测试把 C1 改为 `Archive!C80000`，或将偏移量从 0 改为 1，两份工作簿都由 10 变成 16，可撤销、重做并保存重开。openpyxl 独立读到两份文件的缓存值 16。名称表达式、外部工作簿、动态计算宽高和超预算工作簿仍沿用已有缓存路径。

普通小表和已启用实时计算的大表会把当前公式结果写回 `<v>`。滚动到远端单元格后，已编辑的前置单元格仍用于计算。打包宿主和 openpyxl 分别核对了 6 条与 10,002 条公式的全部数值，后者从 5 到 10,006。缓存写入沿用实时计算的 50,000 单元格预算，手动批量编辑继续沿用原有上限。

### 大文件打开预览

从文件选择器或现有 MCP 打开路径读取声明解压大小至少 1 MiB 的工作簿时，浏览器可先显示第一张可见表 A1:F8 内的数据。每个预读 XML 部件最多取 128 KiB，每个显示值最多 256 个字符。只读预览使用单元格值、公式的已有缓存和可读取的共享文字，编辑与保存仍等待整个 ZIP 的 CRC、体积和工作表校验。打包 Chromium 验证了后续部件 CRC 失败时预览关闭，原文件和它的撤销历史仍可操作。随后可打开有效大文件，整个过程中使用同一个编辑器 iframe。预览不覆盖前缀之外的共享字符串、格式和图表。

### 线程批注

在「审阅 → 显示批注」中可以逐条查看、回复、编辑、解决、重新打开或删除会话。「新建批注」从当前单元格开始会话，已有的普通备注有自己的入口。MCP 的 `xlsx.comment.read` 可以分页读回复。五个编辑操作与窗格共用当前工作表和 Univer 原生备注模型。新消息署名默认为 `Reviewer`，MCP 可以提供本地显示名。导入的作者、时间、消息 ID、已有的 @ 提及和嵌套回复关系在回复或更改解决状态时保留。

保存更新工作表的原生线程部件、工作簿的人员名单及旧阅读器的兼容备注。已验证没有兼容备注的来稿、命名空间前缀、自定义部件路径、相邻普通备注、插行后的锚点，以及实际下载保存重开。同一文件保存后审阅窗格保持打开。删除整行再撤销，能够恢复刚追加的回复及最新的解决状态。独立 XML 解析通过了下载文件中的 11 个部件，并核对 Ada、Reviewer、Bo 的三条消息、父子关系和解决状态。openpyxl 读到了普通备注以及含两条回复的兼容文本。Microsoft Excel 桌面版尚未实测。[上游线程写入](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/xlsx-gateway/src/gateway/xlsx-threaded-comments.ts) · [上游审阅窗格](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/src/renderer/ThreadedCommentsPane.tsx)

### 普通备注中的图片

「审阅 → 批注图片」可查看当前单元格普通备注上的图片，并插入、替换或移除它。MCP 提供 `xlsx.note.read_picture`、`xlsx.note.set_picture` 和 `xlsx.note.remove_picture`。选择本地 PNG、JPEG 或 GIF 后，图片随当前工作表进入原生备注历史。工作簿保存后，Excel 兼容备注用 VML 图片填充引用包里的媒体，修改文字会保留已有图片。移除填充后备注文字仍可读取。文件包可能保留已无备注引用的媒体部件。

包级测试核对了原始媒体字节、既有相邻控件、图片标题、纵横比、移到另一行后的引用和移除。打包宿主验证了窗格插入、MCP 替换与移除、原生撤销、保存重开及单独修改文字。独立读取 Chromium 下载的 XLSX 时，openpyxl 读到了 A1 的备注文字，沿 VML 关系取出的 PNG 通过了 Pillow 校验。桌面 Microsoft Excel 尚未实测。[上游备注文件写入](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/xlsx-gateway/src/gateway/xlsx-notes.ts) · [上游图片操作](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/src/renderer/note-picture-actions.ts)

### 单元格内图片

「插入 → 图片置于单元格」可将本地 PNG、JPEG 或 GIF 放入所选单元格。图片会替换原值，保留单元格格式，支持原生撤销。MCP 的 `xlsx.cell.read_picture` 读取图片类型与已有说明，`xlsx.cell.set_picture` 接受本地路径，`xlsx.cell.remove_picture` 清空该图片值。普通单元格编辑、清除和撤销与图片操作共用当前工作表。

浏览器通过工作簿关系定位 Excel 的 `XLRICHVALUE` 元数据、结构、值和媒体。现有动态数组、既有图片索引及其他工作表的引用可保留。视口按需显示图片。已验证从界面插入、MCP 替换、普通文字覆盖、删除行和撤销，以及下载后重开。独立解析核对了下载文件的 11 个 XML 部件，从 A1 的 `vm` 一直追到名为 `cell-icon.png` 的图片，Pillow 验证了 PNG。另用 XlsxWriter 生成的文件把 B2 的原生图片写入 C4，核对了原有媒体与富值元数据字节。移除单元格图片会解除该单元格的引用，工作簿可能保留未再引用的媒体。Microsoft Excel 桌面版尚未实测。[上游读取](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/native/xlsx-engine/src/richdata.rs) · [上游写入](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/xlsx-gateway/src/gateway/xlsx-cell-image-add.ts)

### 工作簿自定义表格样式

「开始 → 套用表格格式」可选择来稿中声明的表格样式，或 Excel 内置的 21 种浅色、28 种中等和 11 种深色样式。工作簿样式从原有差异格式读取表头、汇总行、条纹、首尾列的配色及边框。保存在表格部件中的样式名称按 XML 转义，工作簿中的样式定义和差异格式保持原样。

MCP 可用 `xlsx.table.list_styles` 分页查名称和来源，`xlsx.table.add` 和 `xlsx.table.set_style` 接受这些名称。创建表格与规范化标题共用一次原生撤销。刚创建的表也可以再次换样式并撤销。打包的 Chromium 宿主验证了菜单选取、MCP 换样式、撤销和重做、保存重开，以及撤销创建后文件中没有多余表格部件。openpyxl 从两份实际下载的工作簿读回了 `North & West` 样式、新表范围 D1:E2 和重复标题规范化后的 `Region2`。独立 XML 解析确认表头样式引用原有的 `FF446688` 色值。包级测试另覆盖带命名空间前缀的表格以及扩展内同名元素的保留。独立样式设计器仍属后续范围。Microsoft Excel 桌面版尚未实测。[上游表格样式](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/native/xlsx-engine/src/table_styles.rs) · [内置样式目录](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/src/renderer/table-styles.ts)

### 工作簿拼写检查

在「审阅 → 拼写检查」或按 F7，编辑器会列出可疑单词。点选结果可跳到对应单元格，并从最多五条建议中选用一条。单次更正和跨工作表的「全部替换」都进入当前工作簿的原生撤销栈。公式、数字、单元格图片、网址和邮箱跳过检查。普通文字和富文本均可更正，保存时保留原有文字分段和格式。

内置词典覆盖美式英语，首次检查时在浏览器本地加载。每次最多检查已载入的 5,000 个含可检查文字的单元格。结果给出检查数、总发现数和下一页位置，并分别标记只检查已加载区域或达到上限。界面语言可单独切换。上游依赖 Electron 系统词典的其他语言仍有差距。[上游审阅面板](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/src/renderer/SpellingDialog.tsx) · [词典许可](../../LICENSE-SPELLING.txt)

「忽略」对该单元格生效至重新检查，「全部忽略」对当前打开的工作簿生效。允许本地存储的宿主会跨文件、跨会话保留拼写开关和最近 500 个加入词典的单词。存储受限时，设置在当前编辑器内生效，MCP 的 `persisted` 返回实际存储结果。审阅偏好独立于工作簿内容及撤销记录。[MCP 协议](../protocol/live-session.md#december-2026-format-operations)

打包版 Chromium 验证了界面更正与 MCP 共用历史、跨表一次撤销和重做、单词忽略、个人词典和重新打开。另以含 100,001 个公式的分块加载文件验证了公式缓存排除、普通编辑覆盖该公式再撤销，以及保存之后撤销并再次导出。远处尚未载入的错词保留原文。openpyxl 独立读回了实际下载文件中的两张工作表，核对了更正后第一段加粗、第二段斜体和保留的原始网址。Microsoft Excel 桌面版尚未实测。

### 分组聚合、正则与占比公式

`GROUPBY` 和 `PIVOTBY` 可以直接使用 Excel 保存的 `SUM`、`AVERAGE` 等函数名，支持基础分组、普通交叉汇总、表头、总计、按分组字段排序和筛选。改动来源单元格、撤销或重新打开工作簿后均可继续重算。多级列标题、按汇总值排序、中间分组小计、顶部总计和并列的多个聚合函数仍有边界。独立文件读取使用与原生计算相同的函数名识别，公式中的字符串、带引号的工作表名以及表格列标题得以保留。[上游分组实现](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/src/renderer/excel-365-aggregators.ts)

`REGEXTEST` 判断是否匹配，`REGEXEXTRACT` 可返回首个、全部匹配或首个匹配的捕获组，`REGEXREPLACE` 支持全部替换或从前、从后指定第几处。`PERCENTOF` 计算部分之和占整体的比例。正则使用浏览器支持的语法子集，可切换大小写模式；无效模式和被表达式检查拒绝的模式返回 Excel 错误值。当前公式仍走挂载工作表的公式编辑和 `xlsx.cell.set_formula`。[上游函数实现](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/sheets/src/renderer/excel-365-functions.ts)

打包 Chromium 验证了「公式 → 插入函数」、MCP、编辑来源数值、撤销、保存重开和再次计算。openpyxl 独立读取两份实际下载文件，核对了六个函数的 `_xlfn.` 标记及结果缓存。分组和透视结果分别为 32 和 12。正则捕获的文本 `012` 保留前导零，替换结果为 `PO-012-x`，占比为 0.5。Microsoft Excel 桌面版尚未实测。

12 月 7 日的联合回归通过了 9 个打包 Chromium 场景，涵盖拼写、公式、表格样式、单元格内图片和备注图片。MCP 启动检查通过了 26 个工具，Antigravity 插件包的五个编辑器在严格内容安全策略下均通过加载和体积检查。正式发布仍需与当前源码匹配的五格式验收证据。[发布验收约定](../adr/0005-reproducible-release-evidence-gate.md)

## 12 月 3 日快照的结构化表与模拟运算表

选择已保存的结构化表，可以在表格设计界面或 `xlsx.table.set_design` 更名、调整矩形范围、切换标题行、汇总行、行列条纹、首末列强调和筛选按钮。表部件、筛选范围、表列和结构化引用随工作簿写回。透视缓存按名称引用表时，重命名会同步更新工作簿内来源。按文件原表名记录连续编辑，沿用 Univer 撤销与恢复日志。

数据选项卡的模拟分析和 `xlsx.calculation.data_table` 可指定一个行输入、一个列输入或两者。挂载工作表按给定值重算公式，恢复原输入，并把采样结果作为普通数值一次写入结果区。单次最多 10,000 个结果；修改模型后需要重新运行。已保存的结果可在 Excel 中直接读取。

发布截图中复现了首次打开工作簿时状态栏停留在 `appStreamingRows` 的问题。现在工作表读取和界面语言目录并行加载，状态栏按当前语言显示文件名与可用行数。回归用例覆盖了单元格数据先到的情况。
