# PPTX upstream review, December 2026

The reviewed range runs from `f2c3d0879df29622d5a447935d2b4aeac033544d` through `91a9ae18403d4763a5da0053018743962d55ba61`. There are 228 commits touching `apps/slides`, `packages/pptx-engine` or `packages/pptx-render`, including bundled snapshots and cross-application changes. The count is reproducible with `git rev-list --count f2c3d087..91a9ae18 -- apps/slides packages/pptx-engine packages/pptx-render`. The review used the format paths, the upstream PR changes and local behavior tests. The local editors continue to use the retained community baseline and the mounted browser presentation. [Upstream comparison](https://github.com/genspark-ai/genoffice/compare/f2c3d087...91a9ae18) · [Local PPTX capability inventory](pptx-capability-inventory.md)

## Native behavior migrated and verified

The PR numbers below identify the original community changes. The tests run against the local format owners, including local adaptations where the upstream implementation depends on a different document model.

| User-visible behavior | Community sources | Representative local regression tests |
| --- | --- | --- |
| Percent-suffixed gradients, autofit, paragraph spacing, bullet sizes, picture crop and opacity, and shape shadow/reflection retain their meaning alongside integer thousandths of a percent. Missing or invalid sizes inherit the prior valid style. Font-size writes stay within the OOXML range through both the edit and rebuild paths. | [#2619](https://github.com/genspark-ai/genoffice/pull/2619), [#2620](https://github.com/genspark-ai/genoffice/pull/2620), #567 | `percent-string-form.test.ts`, `run-metric-nan.test.ts` |
| Recoloring preset, system and non-solid runs replaces the previous fill. Preset color names are case-insensitive. Invalid or absent sRGB values stay unresolved and negative alpha clamps at zero. The recent-color list validates and deduplicates saved values. | #326, #346, #448, #1766, #2621, #2622, #395, #439 | `run-format-fidelity.test.ts`, `color-preset.test.ts`, `srgb-hex-val.test.ts`, `alpha-clamp.test.ts`, `recent-colors.test.ts` |
| Find and Replace handles a match split across styled runs. Text edits preserve paragraph boundaries and moving an edited text object retains its text through a rebuild. | [#1052](https://github.com/genspark-ai/genoffice/pull/1052), [#2402](https://github.com/genspark-ai/genoffice/pull/2402) | `find-replace.test.ts`, `text-patch-paragraph-structure.test.ts` |
| Text wraps according to the source run or inherited language and preserves explicit language tags through structural edits. Japanese, Korean, simplified and traditional Chinese use their own punctuation rules. Hangul word wrapping and Latin mid-word splits follow the run language and paragraph flags. Text boxes, groups and table cells use the same renderer. | [#2523](https://github.com/genspark-ai/genoffice/pull/2523), [f32730ee](https://github.com/genspark-ai/genoffice/commit/f32730eee63500f5d724a3a56ee8b5d19d7da167) | `paragraph-format.test.ts`, `rebuild-fidelity.test.ts`, `text-layout.test.ts`, `build-slide.test.ts` |
| A blank theme stores major and minor fonts separately for Japanese, Korean, simplified Chinese and traditional Chinese. The reader resolves theme references through the relevant font bucket. | [#1941](https://github.com/genspark-ai/genoffice/pull/1941) | `blank.test.ts` |
| The reader honors single-quoted master-graphics and color-map settings, layout geometry regardless of child order and inherited placeholders on pictures and graphic frames. Placeholder style lookup respects its type. | #441, #831, #1408, #1692, #1758 | `hidden-slide.test.ts`, `layout.test.ts`, `default-text-style.test.ts`, `theme-override.test.ts` |
| Table imports recognize alternate boolean spellings and preserve the shading of outer cells containing nested tables. Inserted grid-table spans stay within the actual table, row and column resizing rejects nonfinite values, and merged rows grow to fit their text. | #443, #1309, #1311, #1694, #1786 | `table-style.test.ts`, `table-edit.test.ts`, `insert-grid-table.test.ts`, `table-rowspan-grow.test.ts` |
| Stroke rendering preserves zero-width hairlines, distinguishes system dash patterns, and avoids painting an unsupported image or pattern stroke black. | #1696, #1697, #1700 | `stroke-hairline.test.ts`, `dash-presets.test.ts`, `stroke-unsupported-fill.test.ts` |
| The canvas rejects invalid coordinates and viewport dimensions. Presentations with malformed page sizes open using the existing fallback, and editing a valid size retains its parsed attributes. | #466, #502, #554, #1314 | `slide-size-malformed.test.ts`, `slide-size.test.ts`, `viewport-guard.test.ts`, `coords.test.ts` |
| Group links and slide clipboard relationships tolerate alternate attribute formatting. Shape ID allocation sees single-quoted IDs. Pictures linked only through a p14 media relationship still resolve. Comments containing angle brackets do not prevent XML scanning. | #1316, #1410, #1708, #1763, #2624 | `insert.test.ts`, `insert-extended.test.ts`, `media-smartart-ole.test.ts`, `scan-comment.test.ts`, `clipboard-quoted-rid.test.ts` |
| Chart axis-label sizes and column gap widths tolerate malformed attributes. A too-short embedded EOT font is skipped. Re-parsing an edited slide preserves its dirty state. | #1315, #1786, #2623, #2103 | `chart.test.ts`, `embedded-fonts.test.ts`, `materialize-dirty.test.ts` |
| Notes read attributed text runs, recognize either XML quote style and reuse or repair an empty notes-master list. A pending speaker-note edit is flushed on autosave even before the slide model is marked dirty. Overlapping timer ticks share one save. Custom Show exposes the number of named shows and the correct dialog semantics. | #830, #832, #1312, [#2876](https://github.com/genspark-ai/genoffice/pull/2876), #673 | `speaker-notes.test.ts`, `save-serialization.test.ts`, `custom-show-dialog.test.ts` |
| PNG and JPG export share the visible-slide renderer. JPEG output uses a white backing canvas and downloads with the correct file extension and MIME type. | [#2330](https://github.com/genspark-ai/genoffice/pull/2330) | `export-render.tsx`, `browser-operation-integration.test.ts`; Chromium encoded and decoded a real 200 × 100 JPEG from a 100 × 50 slide. |
| Slide selection follows its part when undoing or redoing a reorder. Both the ribbon and typed history routes use the restored index. A removed or invalid presentation start produces an empty play order. | #668, #811, #2890 | `slide-navigation.test.ts`, `browser-operation-integration.test.ts` |
| Duplicating slides or inserting a slide with a chosen layout preserves order with single-quoted identifiers and allocates a valid unused ID at the schema ceiling. Deleting that slide updates both the presentation and its relationships. | #447, #506 | `slide-id-range.test.ts` |
| Hyperlinks keep their single-quoted IDs and user-authored tooltips when saving and reopening. The existing typed hyperlink setter accepts a tooltip and escapes it as XML. | #446, #1706 | `run-hyperlink.test.ts`, `insert-extended.test.ts`, `browser-operation-integration.test.ts` |
| Notes, comments, layouts, inserted media and charts allocate relationship IDs in both quote styles. Content types are recognized regardless of attribute order, quote style or literal extension characters. New media declarations remain inside the Types element. Clipboard relationship targets are inserted literally. | #1187, #1409, #1519, #1759, #3009 | `relationship-quotes.test.ts`, `xml-utils.test.ts`, `insert-extended.test.ts` |
| Regular table insertion validates row and column counts and clamps merges to the remaining cells. Authored glow, background and transparent border colors with surrounding whitespace retain their original color through save. | #680, #2639, #2640, #2777 | `insert.test.ts`, `effects.test.ts`, `background-promote.test.ts` |
| Imported custom arcs, nested shapes, SmartArt depth, large sections and extended chart caches remain renderable within each format's existing limits. | #681, #682, #684, #872, #991, #1053, #1189, #1191 | `chart.test.ts` and the engine/renderer regression suites below. |
| Textboxes and table cells expose imported OMML equations in their original text order. A bare equation and one wrapped in AlternateContent retain the original equation XML and fallback on a neighboring text edit and paragraph rebuild. An explicit text replacement or deletion removes the original math. | [#2646](https://github.com/genspark-ai/genoffice/pull/2646), [upstream OMML display reader](https://github.com/genspark-ai/genoffice/blob/91a9ae18403d4763a5da0053018743962d55ba61/packages/pptx-engine/src/omml-text.ts) | `parse.test.ts`, `equation-preservation.test.ts` |
| Cartesian charts with a numeric date axis sort categories chronologically and move values, point colors and cell-linked labels together. Bars and lines in a combination chart show a series' point labels when provided. | [#1308](https://github.com/genspark-ai/genoffice/pull/1308) | `chart.test.ts`, `build-chart.test.ts` |
| Slide Master view inserts a text box, preset shape, line or connector into a master or a layout. A text box opens for typing. The drawing canvas and `pptx.master.object.add` write to the same native part with shared undo/redo. Master decorations refresh when a dependent layout opens. | [#2178](https://github.com/genspark-ai/genoffice/pull/2178), [adeae736](https://github.com/genspark-ai/genoffice/commit/adeae7366bf1b2bd4d0c980920a9025d4af7d018) | `master-artwork.test.ts` and `pptx-master-artwork.spec.ts` check native XML, shared undo/redo and reopening. Chromium draws a master text box and layout arrow, adds an ellipse through the typed route, saves the PPTX and reopens the inherited branding on a referencing slide. |
| Applying a gallery style patches the outer table property record, including an empty record or one with single-quoted right-to-left flags. A nested table retains its own style. | [#1709](https://github.com/genspark-ai/genoffice/pull/1709) and local nested-table regression | `table-edit.test.ts`, `pptx.table.set_style` |

### Copy selected objects as a PNG

The object menu’s **Copy as Picture** command and `pptx.object.copy_as_image` write the same transparent PNG to the browser clipboard. The typed command takes one slide index and explicit object IDs and returns pixel dimensions. The mounted presentation supplies the render tree. The crop follows the selected objects’ painted bounds and original stacking order, including off-slide objects and rotation. An explicitly selected full-page picture or shape can be copied on its own. The slide background and unselected objects remain outside the image. Oversized selections scale down to fit 8,192 pixels per side and 16 megapixels. [Upstream #522](https://github.com/genspark-ai/genoffice/pull/522)

Ordinary object Copy also supplies a PNG to other applications and preserves editable object paste within the editor. A later copy in another application takes precedence when the browser permits reading the clipboard. Copy as Picture requires the site and its embedding host to allow clipboard writes. Normal Copy retains the editor’s editable clipboard if the browser denies the external write. Copying leaves the slide content, dirty state, recovery checkpoints and undo history intact.

Packaged Chromium regressions use the editor menu and typed MCP, read actual clipboard pixels, check rotation, transparency and overlap, and exercise normal object paste. A two-origin Chromium host also verified the SDK’s clipboard-write delegation and the rejection when the host withholds it. The Slides resource requests this permission through its MCP Apps metadata. The operation registry test covers input validation and recovery semantics. See `tests/visual/pptx-community.spec.ts` and `apps/slides/tests/operation-registry.test.ts`.

### Embedded chart data

The local review of [#2090](https://github.com/genspark-ai/genoffice/pull/2090) reproduced loss of a worksheet formula when changing a chart title. A style edit now retains the complete embedded XLSX bytes, original series references, external-data relationship and its update setting. The data editor also reads back the actual x coordinates of a scatter chart.

When a data edit targets a rectangular range on one worksheet, the writer updates the changed chart cells in that worksheet. Workbook-only cells, unchanged formulas, blank values and extra worksheets survive save and reopen. Tests cover a quoted Chinese worksheet name containing an apostrophe and a source range starting at C5. A shared embedded workbook is copied for the edited chart, and an external workbook stays outside the write path. Expansion into occupied cells and edits intersecting merged cells or multi-cell formulas fail before the presentation changes. The mounted integration regression checks that a rejected edit preserves the editable object's ID, imported marker and undo history. See `chart-workbook.test.ts` and `browser-operation-integration.test.ts`.

### 多区域及命名图表数据

「图表设计 → 编辑数据」和 `pptx.chart.update` 可以更改内嵌工作簿里不相邻的分类、系列名和数值。一个系列可以横向或纵向读取多个区段，也可以跨工作表。工作表名支持逗号和单引号。可解析为固定绝对区域的工作簿名称与工作表局部名称保留原引用，局部同名定义优先。直接引用可沿末段的已知方向扩展到空单元格，也可缩短范围。末段只有一个单元格时，增加数据点需要明确的延伸方向。

数字零和空点分别保存。MCP 的系列数值用 `null` 表示空点，界面留空效果相同。图表数据编辑保留链接标题、未改的缓存点、数字格式及外部数据的更新设置。日期轴可按时间排序绘图，编辑器仍按工作簿中的原顺序定位数据。已有数值型分类可输入数值或 ISO 日期，保存为数值单元格。直接写在图表里的系列名可以改名，工作簿中的同名表头仍保留原内容。

打包 Chromium 用一张按工作表局部名称跨表取数的图表验证了界面修改、MCP 撤销和重做、MCP 修改、下载和重开。开源表格读取器 openpyxl 独立读回了内嵌文件，三个销售额为 11、21、33，旁边的求和公式及同名的工作簿级定义均保留。引擎回归另验证了区段扩缩、链接标题和按日期排序的源数据。外部引用、依赖活动单元格的相对名称、循环名称以及要求同一单元格保存不同值的编辑会返回错误。本地表格与动态名称的后续支持见下节。本轮使用 Chromium 和独立文件读取器，Microsoft PowerPoint 桌面版尚未实测。[上游内嵌工作簿](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/pptx-engine/src/chart-workbook.ts)

### 内嵌表格与动态图表引用

「图表设计 → 编辑数据」和 `pptx.chart.update` 可以修改来自 Excel 原生表格的数据。表名和列名按工作簿实际的工作表关系、表区域和列顺序定位。例如 `Sales[North]` 和 `Sales[[#Data],[North]]` 指向同一列的数据行，编辑其中的数值会保留表头和汇总行。连续多列也可作为 INDEX 的输入。图表、工作簿级名称和工作表局部名称都保留原公式。

对于内嵌工作簿内的 OFFSET、INDEX 起止点和 A1 形式的 INDIRECT，编辑器能使用整数、单元格里的数字或地址文字、ROWS、COLUMNS、COUNT 和 COUNTA 确定目标。整列计数只读取已存储的单元格。保存前再核对编辑后的起止地址。若改动会移动或缩短目标区域，整次编辑会返回错误，保留原稿和撤销历史。需要重算其他公式才能知道的控制值、外部工作簿、任意公式求值、改表头或汇总行、覆盖表格计算列及调整名称定义仍有边界。

打包 Chromium 验证了同一编辑器中依次用界面修改、MCP 撤销和重做、MCP 再次修改、界面保存和重开。python-pptx 和 openpyxl 分别读取下载稿和内嵌 XLSX，核对到两组数值 11、21、33 和 0、空、6，原生表区域 D4:G8、汇总公式、两个作用域的同名定义均保留。LibreOffice 将同一文件导成单页 PDF，页面文字包含 Q1、Q2、Q3、North 和 South sales。桌面 PowerPoint 仍待实测。[内嵌文件回归](../../packages/pptx-engine/tests/chart-source-references.test.ts) · [打包宿主用例](../../tests/visual/pptx-media.spec.ts)

### 运动路径手柄

在「动画」选项卡或动画窗格选中一个已有路径效果，拖动虚线可以平移整条路径。「编辑顶点」可以拖动端点、折点和三次贝塞尔控制点，双击曲线可以在原曲线上加点。拖动时预览，松开后记入一次原生撤销。画布和放映预览共用相对坐标解析，支持直线、三次曲线及闭合路径。导入的其他命令和坐标不完整的路径保留在文件中。

`pptx.animation.list` 分页返回当前页的动画、对象标识、触发时间及原生路径。`pptx.animation.set_motion_path` 按窗格序号和对象标识只更新相应效果的 `p:animMotion/@path`。可传入上次读到的 `expectedPath` 来检查目标是否已变化。单个效果内有多个运动行为或只给出了隐式路径时，定向编辑会返回错误。

打包 Chromium 在同一个挂载会话内拖动端点，通过 MCP 撤销、重做和改曲线，再用鼠标调整控制点、插点、平移、保存和重开。独立使用 python-pptx 和 XML 读取器打开下载文件，核对两段三次曲线和整个路径的平移量。路径历时 700 毫秒，随后的淡入仍在第 850 毫秒开始。引擎回归还逐字节核对了其他预设编号、路径角度和固定编辑模式。此轮桌面 PowerPoint 尚未实测。[上游手柄](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/slides/src/renderer/MotionPathHandles.tsx) · [打包浏览器用例](../../tests/visual/pptx-motion-path.spec.ts)

### 原生 3D 模型与视图

“插入 → 3D 模型”和 `pptx.model3d.add_bytes` 将 GLB 2.0 原样嵌入当前演示文稿。选中模型后，可以拖动中心手柄绕两个轴旋转，也可以选正面、背面、左、右、上、下或左前上方。MCP 按度读取和设置三个轴。每次拖动松手或切换视图只产生一步原生撤销，取消拖动和重复设置当前角度保留历史。撤销和重做通过文件中的对象标识恢复选区。

保存时，模型关系指向原有 GLB，原生 3D 渲染缓存和兼容图片指向同一张更新后的 PNG。复制到多页的模型共享几何文件，各页保留自己的朝向和预览。旧版嵌入有效 GLB 的海报在首次旋转时升级，单纯打开或保存会保留原来的表示。文本型 `.gltf` 延用原文件和海报形式。生成新预览需要浏览器 WebGL 和可在本地读取的模型资源。已有文件的其他相机和灯光设置随包保留，自定义光照的显示效果尚未与桌面 PowerPoint 对照。

打包 Chromium 测试通过本地文件选择器插入模型，验证取消拖动、鼠标旋转、预设视图、MCP 读取与设置、共享撤销及下载重开。Python 独立打开下载的 PPTX，核对原生旋转为 X 30°、Y −50°、Z 10°，GLB 保留两个材质，兼容 PNG 为 945 × 630 像素，能读出红、蓝两面和透明背景。[上游模型写入](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/pptx-engine/src/model3d.ts) · [原生文件测试](../../packages/pptx-engine/tests/model3d.test.ts) · [打包浏览器测试](../../tests/visual/pptx-model3d.spec.ts)

本轮 PPTX 引擎通过 1,010 项测试，渲染器通过 276 项，Slides 通过 306 项。两个模型场景和三个图表、运动路径场景在最终打包的 Chromium 编辑器中通过。Codex 与 Antigravity 两个包均已生成。当前源码仍缺少匹配的发布批准，门禁结果为 `source_mismatch`。

### 逐页旁白

“幻灯片放映 → 录制”可从头或从当前页开始，支持暂停、继续、保存和放弃。浏览器在用户启动录制后请求麦克风。回访同一页时拼接该页的片段，暂停与结束画面的停留时间不计入旁白。每页保存为内嵌的 24 kHz 单声道 PCM WAV，同时写入 PowerPoint 的原生播放命令、旁白标记和换页时长。清除旁白保留换页时长及普通音视频。

`pptx.narration.get`、`pptx.narration.set` 和 `pptx.narration.clear` 共用当前演示文稿。写入多页只需一次撤销。MCP 可提供已有的 16 位 PCM WAV，默认按音频时长换页，也可指定停留时间。录制稿绑定开始时的演示文稿和幻灯片，换文件后不能写入另一份文稿。[上游原生旁白](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/pptx-engine/src/narration.ts) · [上游逐页录制](https://github.com/genspark-ai/genoffice/tree/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/apps/slides/src/renderer/narration)

打包 Chromium 使用合成麦克风验证两页录音、暂停与继续、放弃重录、拒绝权限、撤销、重做、保存和重开。独立使用 python-pptx、ZIP/XML 和 WAV 解码器核对两页的原生播放目标、音量采样和换页时间。两页的录音与实际换页时长可以分别读取。单测另覆盖界面和 MCP 同时写入、已删除的幻灯片路径被复用、无效的第二段录音、共享媒体清理和原有动画保留。此轮未使用实体麦克风或桌面 PowerPoint。

相邻回归修复了选中运动路径顶点后立即拖动控制点时偶尔无法命中的问题。画布现在会同步更新控制点的点击区域。该拖动场景连续运行三次通过。

本轮根工作区通过 5,655 项测试，其中 Slides 318 项。PPTX 引擎另通过 1,015 项，渲染器 276 项。打包 Chromium 通过 10 个旁白、媒体、图表、3D 和运动路径场景。最终两页样本的音频分别为 2,255 ms 和 1,165 ms，文件中记录的换页时长分别为 2,255 ms 和 1,215 ms。两个插件包、MCP 冒烟、操作清单和包体预算通过。发布批准仍绑定此前源码，当前门禁返回 `source_mismatch`。

## Existing local behavior verified

- Before changing implementation, the local finite chart-axis checks passed the upstream min/max regression and the renderer already passed the upstream grapheme measurement regression. Both regression cases are retained. The animation timing cleanup and SmartArt fallback depth regression tests also passed against the retained implementations (#1185 and #838). [#613](https://github.com/genspark-ai/genoffice/pull/613) · [#1055](https://github.com/genspark-ai/genoffice/pull/1055)
- Other changes already present in the December working tree include editable chart workbooks, base-26 column references beyond Z, 1904-date-system categories, A3/A4/portrait/custom slide sizes and 4-up/9-up handouts with ordering. Their implementation and browser routes are tracked in the December review and format inventory. [December review](upstream-review-2026-12-03.md) · [PPTX capability inventory](pptx-capability-inventory.md) · [#2090](https://github.com/genspark-ai/genoffice/pull/2090) · [#2102](https://github.com/genspark-ai/genoffice/pull/2102) · [#948](https://github.com/genspark-ai/genoffice/pull/948) · [#461](https://github.com/genspark-ai/genoffice/pull/461) · [#2199](https://github.com/genspark-ai/genoffice/pull/2199) · [#2533](https://github.com/genspark-ai/genoffice/pull/2533)

## Remaining upstream work

| Area | Remaining behavior or dependency |
| --- | --- |
| Master authoring, slideshow, media and export | Browser per-slide narration (#2056) and native GLB rotation (#2091) are covered above. Capture and autoplay on a particular host depend on its microphone and media permissions. Recording and playback on desktop PowerPoint remain unverified. |
| Math, chart labels and typography | The equation stays in OOXML while the editor shows its one-line reading. Direct mathematical typesetting, formula-tree editing, and a separate shape-level AlternateContent wrapper were outside the tested paragraph path. Halfwidth kana voicing marks (U+FF9E/U+FF9F) stay in the preceding grapheme cluster. Em dashes after Han characters retain the existing renderer behavior. The upstream PowerPoint probes document both differences. |
| Rendering and large-file behavior | Chart and SmartArt limits, nested groups, image cache limits, logarithmic axes and very large deck export each have separate upstream work. Full desktop benchmarks and LibreOffice fidelity scorecards (#2918) have separate dependencies. |
| Host integrations | Native print-device selection, copies and duplex (#2378), legacy binary PowerPoint conversion (#2509), ODP import (#1982), desktop file transport, system font discovery and provider/account controls use upstream host services. The local renderer exposes its existing browser print and PPTX editing paths. |

The scope count includes snapshots whose titles summarize multiple formats. It measures changes touching the selected directories. It does not establish per-feature parity across snapshot contents. No desktop PowerPoint or physical printer was used for this pass.

## Verification

Run each of the format suites with `npm test -w @genoffice/pptx-engine`, `npm test -w @genoffice/pptx-render` and `npm test -w @genoffice/slides`. Run `npm run typecheck -w` with each of the same workspace names. The source run before the clipboard addition passed **994 engine tests** across 97 files, **276 renderer tests** across 16 files and **296 Slides tests** across 29 files. All three TypeScript checks passed. The typed `pptx.text.set_paragraphs` integration test also checked byte-for-byte retention of a native equation in the recovered PPTX and successful undo. The release gate and packaged browser checks are tracked separately.

For #2523 the four focused suites passed 160 tests, including regeneration and reparsing of source language tags and paragraph wrapping flags. The slide renderer fixture verifies the explicit Korean editing-language fallback. Untagged text uses neutral rules by default.

### Native table styles

Table Design and `pptx.table.set_style` accept a native table style GUID and independently toggle the first and last row, first and last column, and row or column banding. Direct style changes preserve cell fills, borders, the table background, and extension data. Selecting a built-in works alongside embedded custom definitions. A style ID can be combined with region flags. A named preset uses its existing whole-style behavior. Agent edits and native history refresh the Save control from the mounted presentation’s dirty state.

Package, host and Chromium regressions cover self-closing properties, an inline style, nested extension data, native undo/redo, saving from the Ribbon after MCP redo and reopening the downloaded PPTX. Tests are in `table-edit.test.ts`, `table-style.test.ts`, `browser-operation-integration.test.ts` and `pptx-community.spec.ts`. [Upstream property-record regression](https://github.com/genspark-ai/genoffice/pull/1709) · [Community built-in style resolution](https://github.com/genspark-ai/genoffice/blob/91a9ae18403d4763a5da0053018743962d55ba61/packages/pptx-engine/src/table-style.ts#L462-L480)

### 原生数学公式

在“插入 → 公式”输入 LaTeX 或选用内置示例。未编辑文字时可创建独立公式框，文字编辑中则从当前光标插入。选中含公式的对象后，可在同一面板选择已有公式，修改分数、根式、上下标等结构。文本框、形状、普通表格单元格及组合中的直接文本成员共用当前演示文稿的撤销和重做。画布、缩略图和放映使用同一份公式排版。

`pptx.equation.list` 返回所在对象、可选的组合或单元格、段落、文字段、可读文本和 LaTeX。无法转换的原有 Office Math 仍可读取和原样保存，返回的 `latex` 为 `null`。`pptx.equation.insert` 可创建公式框或指定段落内的 UTF-16 光标偏移。`pptx.equation.update` 可用 `expectedLatex` 核对所选公式。输入无效、目标失效和无变化的修改均保留既有历史。

写出的 PPTX 在原生分支保留 Office Math，兼容分支提供单行读法。PowerPoint for Mac 16.108 写出的样稿覆盖行内及表格公式。打包 Chromium 中已验证工具栏、画布分数线、MCP、撤销和保存重开。LibreOfficeDev 打开输出并导出 PDF，读到兼容文本 `81/9`。独立 XML 读取器在 PPTX 原生分支读到分子 `81`、分母 `9`。本轮没有运行 Microsoft PowerPoint 桌面回存。[上游原生公式](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/pptx-ops/src/equation-run.ts) · [上游公式排版](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/pptx-render/src/equation.ts)

## 12 月 3 日快照的原生 SmartArt

选中导入的 SmartArt 后，可从设计面板编辑文字、插入和删除节点、升降级、切换支持的布局和配色。`pptx.smartart.inspect` 返回分层路径、布局、配色及文字编辑限制，`pptx.smartart.edit` 通过同一份演示文稿执行命令。节点路径从零开始。

编辑直接更新 DiagramML 数据模型、相关布局、颜色定义与绘图缓存。共用部件的图在编辑时分离，保留另一张幻灯片的内容。未知外部布局只允许能同步更新缓存的文字修改。带图片的图保留原图像依赖，布局替换受限。文稿原生历史支持撤销，文件重开后仍是可编辑的 SmartArt。
