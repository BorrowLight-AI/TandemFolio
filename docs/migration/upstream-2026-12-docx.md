# DOCX 基础编辑与保存补充迁移，2026-12-03

本轮核对 GenOffice `f2c3d0879df29622d5a447935d2b4aeac033544d` 到 `91a9ae18403d4763a5da0053018743962d55ba61` 的社区代码。`apps/docs` 和 `packages/docx-engine` 两个目录在此区间合计有 402 个非合并提交，文件名差异覆盖 2,545 个路径。两项数字用于界定核查范围。上一轮已接入的独立比较修订稿、段落标记审阅、字符缩进、自定义 XML 和保持视口位置见[五格式迁移记录](upstream-review-2026-12-03.md)。

## 本地行为、来源与回归

| 日常操作 | 原生文档或编辑器行为 | 社区来源与本地落点 |
| --- | --- | --- |
| 编辑链接附近的文字，保存并重开 | 保留外部目标、单独的书签锚点、工具提示、访问历史、目标框架和文档定位。相邻的同地址链接如果属性不同，保存后仍分开。正文关系部件只有自闭合根节点时也能新增链接，目标中的美元符号序列按原文保存。 | `packages/docx-engine/src/{types,parse,parse-props,generate,patch}.ts`；`apps/docs/src/renderer/editor/{marks,convert}.ts`。移植链接属性处理并将关系根节点和字面量修复适配到本地正文写入器。[#2953](https://github.com/genspark-ai/genoffice/pull/2953) · [#2982](https://github.com/genspark-ai/genoffice/pull/2982) · [#2943](https://github.com/genspark-ai/genoffice/pull/2943) · [#2976](https://github.com/genspark-ai/genoffice/pull/2976) |
| 比较两份正文并导出修订稿 | 两份文档可使用同一关系编号指向不同的 URL。比较读取各自的实际目标，导出的旧、新链接各自解析到正确地址。段落匹配和词级差异共用忽略大小写和空白选项；配对时复用词元与样式并滚动计算相似度，保留本地原有计算上限。 | `packages/docx-engine/src/compare.ts`。本地关系重分配和选项传播与上游比较优化一起接入原有 `docx.document.compare`。[#3039](https://github.com/genspark-ai/genoffice/pull/3039) · [#3040](https://github.com/genspark-ai/genoffice/pull/3040) |
| 比较普通表格单元格内的文字 | 两稿行、列及单元格段落结构一致时，比较生成单元格内的原生 `w:ins`、`w:del`。Word 文件中的表格几何和未变段落保持原样。编辑器接受全部修订并重开得到新版内容，拒绝并重开得到原版内容。预览读取完整单元格文字，包含第 120 个字符之后的差异。 | 本地补充现有上游比较内核的表格适配，复用 `packages/docx-engine/src/{compare,generate,index}.ts` 和 `apps/docs/src/renderer/editor/compare.ts`。导出用 `docx.document.compare`；审阅用 `docx.revision.apply_decision`。[原始比较路径 #2119](https://github.com/genspark-ai/genoffice/pull/2119) |
| 比较普通表格的新增行、删除行 | 同列数的浅层表格按相同行对齐，其间有相似文字的行仍逐单元格比较。新增或删除整行写作原生 `w:trPr/w:ins`、`w:trPr/w:del`，保留行属性并作为一项修订接受或拒绝。 | 本地 `packages/docx-engine/src/compare.ts` 适配原有比较入口，沿用表格解析、TipTap 行节点和 `docx.revision.apply_decision`。结构标记参照[上游行比较实现](https://github.com/genspark-ai/genoffice/blob/91a9ae18403d4763a5da0053018743962d55ba61/packages/docx-engine/src/compare-story.ts#L793-L819)。本地整行修订使用行标记，行内文字保留原始 XML。 |
| 比较普通表格中整列的增减 | 两稿行顺序相同、保留列的内容与宽度一致时，比较识别一列或多列插入、删除。修订稿合并两组列，并在每个受影响单元格写入原生 `w:cellIns` 或 `w:cellDel`、段落标记及文字修订。同列跨行作为一项审阅，接受删除或拒绝插入时同时移除单元格和网格列。 | `packages/docx-engine/src/{compare,patch}.ts`、`apps/docs/src/renderer/editor/{revisions,table-actions,convert,extensions}.ts`；使用原有比较、审阅与撤销接口。[上游单元格修订](https://github.com/genspark-ai/genoffice/blob/91a9ae18403d4763a5da0053018743962d55ba61/packages/docx-engine/src/compare-story.ts#L1075-L1106) |
| 编辑表格内的段落样式与书签 | 段落的 `w:pStyle`、普通书签和 `_Toc` 等隐藏书签在重建单元格后仍存在。书签编号在正文和表格中避开已有编号。仅改文字时，既有快速保存路径继续复用相邻单元格原始 XML。 | `packages/docx-engine/src/{types,parse,generate,patch,index}.ts`；`apps/docs/src/renderer/editor/convert.ts`。独立生成表格时还覆盖两个不同书签名称哈希碰撞的情形。[#2810](https://github.com/genspark-ai/genoffice/pull/2810) |
| 对含删除域的段落接受或拒绝修订 | 支持本地已能表示的完整删除域，回归覆盖 `REF`。接受删除会移除域，拒绝删除会恢复域和其缓存文字，保留修订时使用 `w:delInstrText` 和 `w:delText`。仅删除域的一部分时继续透传原始段落。 | `packages/docx-engine/src/{parse-props,parse,generate}.ts`。复用既有审阅命令 `docx.revision.apply_decision`。[#3013](https://github.com/genspark-ai/genoffice/pull/3013) |
| 在样式不全的导入稿里设置标题 | 缺少对应标题样式时写入标题大纲级别。整个样式部件缺失时一起补齐包关系和内容类型，已有本地化标题样式时沿用原定义。重开仍识别为指定级别的标题。 | 将社区样式写入行为适配到 `packages/docx-engine/src/{blank,patch}.ts`，沿用 `docx.paragraph.set_heading_level`。[#2215](https://github.com/genspark-ai/genoffice/pull/2215) |
| 修改文本框和列表标签，读取内容控件 | 含 `$$`、`$&` 等序列的形状文字和新编号定义按字面量生成原生 XML。内容控件的首段若是带属性的自闭合 `w:p`，不会吞掉下一段。 | `packages/docx-engine/src/{generate,patch,parse-sdt}.ts`。编号修改使用本地已有的新定义写入路径。[#2979](https://github.com/genspark-ai/genoffice/pull/2979) · [#3011](https://github.com/genspark-ai/genoffice/pull/3011) |
| 编辑含多列数据的原生图表，查看宽图表 | 图表系列引用及内嵌 XLSX 的创建和改写均以 Excel 列名跨过 Z。原生绘图指定宽度时，渲染与开始拖动使用作者尺寸；没有尺寸时使用原有默认值。 | `packages/docx-engine/src/chart.ts`；`apps/docs/src/renderer/editor/{extensions,protected-render}.ts`。现有图表命令为 `docx.chart.insert` 和 `docx.chart.update`。[#834](https://github.com/genspark-ai/genoffice/pull/834) · [#2811](https://github.com/genspark-ai/genoffice/pull/2811) |
| 查看状态栏和文档统计 | 从挂载的编辑器文档读取嵌套表格、行内数学和注音基字。注音提示不会重复计入，混合中西文继续使用本地计数规则。 | `apps/docs/src/renderer/{App.tsx,word-count.ts}`。[#778](https://github.com/genspark-ai/genoffice/pull/778) · [#2853](https://github.com/genspark-ai/genoffice/pull/2853) |
| 删除一列或多列 | 功能区、右键和 `docx.table.delete_columns` 共享宽度更新。固定宽度表扣除所删列的宽度，并更新原生 `w:tblW` 与 `w:tblGrid`，百分比表在保留列之间重新分配比例。合并单元格及单次撤销均有回归。 | `apps/docs/src/renderer/editor/table-actions.ts`、`components/{Ribbon,ContextMenu}.tsx`、`packages/docx-engine/src/generate.ts`。[#2238](https://github.com/genspark-ai/genoffice/pull/2238) |
| 审阅可编辑文本框的段落格式修订 | `docx.revision.apply_decision` 可接受或拒绝 `w:pPrChange`。接受保留当前段落属性，拒绝恢复修订记录内的原始属性，包括没有直接格式的空属性节点。仅审阅时保留书签、段落标签及其余内容；在同一段落里先改文字再审阅、再改文字，也可保存重开。 | `packages/docx-engine/src/{types,parse,generate}.ts`，`apps/docs/src/renderer/editor/{revisions,convert,textbox-actions}.ts`。本地以文本框和段落位置映射到既有审阅与撤销路径。[#2812](https://github.com/genspark-ai/genoffice/pull/2812) · [#2903](https://github.com/genspark-ai/genoffice/pull/2903) |
| 打开层级目录中的页眉页脚图片 | 使用页眉或页脚的实际部件位置解析图片关系，包括上级目录 `../media/…`。目录中的页眉徽标在修改正文后保存重开仍显示。 | `packages/docx-engine/src/{parse,resource-cleanup}.ts` 复用包内相对路径解析器。上游改动位于图片关系写入器，本地回归覆盖既有图片的读取和保留。[#2978](https://github.com/genspark-ai/genoffice/pull/2978) |
| 打开含主题色的图表 | 系列填色和调色板能识别带首尾空格的十六进制颜色。 | `chart-parse-model.test.ts`，读取已有 Word 图表系列和主题色。[#2263](https://github.com/genspark-ai/genoffice/pull/2263) |
| 比较同名文件或未保存的修改 | 两个“审阅 → 比较”入口都以只读方式取得另一稿，文件名及修改时间相同也保留原稿的 Save 目标。摘要和导出都从挂载编辑器取得当前正文。若导出期间目标路径被其他程序占用，已存在的文件保留，再次导出选择新名字。 | `compare-file-binding.test.ts`、`document-save-store.test.ts`、`docx-community.spec.ts`。 |

### 脚注和批注往返

重建脚注部件时保留空条目、相邻脚注和使用单引号的分隔符。脚注或批注文本中的空段落及数字字符引用通过同一文本补丁路径处理。脚注保留拉丁及东亚字体、显式关闭的字形样式；重复引用可在编辑正文后仍指向原脚注。回归见 `notes.test.ts`、`note-refs.test.ts`。[#1289](https://github.com/genspark-ai/genoffice/pull/1289) · [#1290](https://github.com/genspark-ai/genoffice/pull/1290) · [#421](https://github.com/genspark-ai/genoffice/pull/421) · [#319](https://github.com/genspark-ai/genoffice/pull/319) · [#1474](https://github.com/genspark-ai/genoffice/pull/1474)

在同一篇 Word 文档中剪切并粘贴脚注锚点，保存后保留原有的 `w:footnoteReference`、书签范围、后续 `NOTEREF` 域以及脚注内容。复制仍在正文中的脚注、重复粘贴或将标记粘到另一篇文档时，粘贴结果为可读序号。挂载编辑器只从最近一次剪贴板复制取回同文档的原生标记，打开新文档或重建编辑历史后清除此记录。此项是 Markdown 脚注导出与 DOCX 原生编辑之间的本地兼容修复。两端实际往返及重名书签回归见 `apps/docs/tests/note-clipboard.test.ts`，浏览器剪切、粘贴、保存和换文档场景见 `tests/visual/docx-note-clipboard.spec.ts`。

## 验证

- `vitest run --project @genoffice/docs --project @genoffice/docx-engine` 运行编辑器和引擎两个完整套件。`npm run typecheck -w @genoffice/docs` 与 `npm run typecheck -w @genoffice/docx-engine` 分别检查两个包。本轮完整运行 255 个测试文件，2,798 项通过、1 项跳过；两个包的类型检查均通过。
- 编辑器回归在 `apps/docs/tests/{hyperlink-anchor-save,table-cell-style,table-delete-column,compare-table-review,textbox-property-review,deleted-field-review,chart-authored-width,word-count}.test.ts`。其中修订测试创建真实 TipTap 实例，通过本地审阅命令接受和拒绝，在生成的 DOCX 中逐一验证结果。
- 包级回归在 `packages/docx-engine/tests/{hyperlink-regeneration,table-cell-anchors,compare-redline,missing-heading-style,numbering-literal-dollar,textbox-edit,sdt-selfclosing,chart-workbook-columns,hf-images}.test.ts`。覆盖保存和重新解析、关系目标、书签 ID、修订标记、样式部件、含 28 个系列的内嵌工作表。`tests/helpers/strict-xml.ts` 检查 ZIP 内 XML 语法。另用 LibreOfficeDev 26.8 无界面打开并导出一对输入和独立表格修订稿，三份均输出一页 PDF。原稿为 `USD 120`，新版为 `EUR 150`，修订稿的渲染文字包含两组值。未在 Microsoft Word 桌面版中验证。

### 普通表增删行验证

- `apps/docs/tests/compare-table-review.test.ts` 的 13 项覆盖相邻增行与文字编辑、同时增删行、修订作者及日期、原件字节、接受与拒绝、共享撤销与重做、保存后重新解析，以及拒绝不完整的跨段书签。此时 DOCX 引擎和编辑器全量共 2,804 项通过、1 项跳过，两个工作区的 TypeScript 检查通过。
- `tests/visual/docx-comparison-rows.spec.ts` 在独立端口运行 Chromium，用当前源码构建的编辑器比较两份文件、下载修订稿、重开审阅。接受和拒绝均可在保存前通过 MCP 撤销并重做，再分别保存获得新版和原版行序。两份输入文件字节保持原样。
- LibreOfficeDev 将原稿、新版与修订稿各导出一页 PDF。原稿显示旧行，新版显示新行，修订稿显示两者。当前编辑器在物理保存后重新解析 DOCX，如果文档结构因保存而重建，将重置编辑历史。撤销与重做的验证发生在物理保存前。此次未使用桌面 Microsoft Word。

### 普通表增删列验证

- `apps/docs/tests/compare-column-review.test.ts` 的 7 项覆盖非连续列、最后一行选择当前列、原件字节保留和不支持的复杂组合。新增列、删除列各自经过接受和拒绝、共享 Undo/Redo、保存并重开。验证单元格内容、列数、`w:tblW` 和每个 `w:gridCol` 的原始 twip 数，包括无法表示成整数 CSS 像素的列宽。
- `tests/visual/docx-comparison-rows.spec.ts` 在 Chromium 的同一个挂载编辑器中验证增删行、新增列和删除列三个场景，均通过。单元格标记配套写入段落和文字修订后，LibreOfficeDev 另存两份 DOCX 均保留两行上的列修订和文字修订。桌面 Microsoft Word 的交互式接受与拒绝尚未实测。
- 此次独立打包的 DOCX 编辑器为 3,648,345 字节，既有发布上限为 3,650,000 字节。

## 范围和余项

- 表格重建保留段落书签名称，并在段首生成成对的起止标记。跨段或跨单元格的任意书签范围仍待验证。普通矩形表可以同时增删行列、改写保留列文字，详见下方记录。正文表格的合并、跳过网格列、嵌套，以及含域、链接、图片或已有修订的结构变化仍有导出限制。删除内容中依赖原包的样式、编号或不识别的命名空间也会拒绝导出。
- 比较覆盖正文简单外部链接和前一轮的常规行内图片。未支持的引用或富对象在变化段落中仍可触发安全拒绝。后续的节引用和复杂域进展见本页下方验收记录。多位审阅者的副本合并保留为第二阶段候选。
- 在页眉编辑界面插入全新图片、复杂只读文本框内的各类修订与其他表格尺寸功能仍是独立候选。邮件合并、标签、MathType 转换和桌面集成超出本轮基础编辑范围。[文本框](https://github.com/genspark-ai/genoffice/pull/2812) · [列宽](https://github.com/genspark-ai/genoffice/pull/2238)

## 按节比较页眉和页脚

同一节中显式关联的默认、首页和偶数页部件按逻辑位置匹配。两稿可使用不同关系编号、文件名和目录。对应的普通文本段落写入原生 `w:ins`、`w:del`，保留修订作者和未改的段落属性。共享部件只审阅一次。仅改页眉时，只读摘要会指出页眉类型和节号。重开独立修订稿后，可从审阅工具栏或 `docx.revision.apply_decision` 接受或拒绝，保存前可撤销和重做。[上游比较实现](https://github.com/genspark-ai/genoffice/pull/2119)

12 月 3 日的首轮验收覆盖节引用对应且段落数相同的普通文本。12 月 4 日增加了下列富内容和整段增删。缺失的节引用、冲突的共享引用和无法安全迁入的跨包资源仍会拒绝导出。保持原样的复杂页眉可随其他部件中的修改保留。包级测试为 `compare-header-footer.test.ts`，编辑器测试为 `header-footer-review.test.ts`、`compare.test.ts` 与 `compare-file-binding.test.ts`，浏览器测试为 `docx-comparison-rows.spec.ts`。

独立的 LibreOffice 往返得到五份可读的一页 PDF。原稿和拒绝稿为 “Draft report”，新版和接受稿为 “Final report”，修订稿显示两段文字。LibreOffice 另存 DOCX 后，其默认页眉关系指向的部件仍含对应的插入和删除。

## 12 月 4 日页眉页脚的段落、域和图片

- 在同一节与同一页型的页眉或页脚内增删整段，包括空段落。修订同时记录段落标记和内容，接受或拒绝后得到所选版本的段落数。两个包的样式表、编号和默认主题一致时，可恢复使用共同段落样式的删行。未改的排版表格可与发生变化的普通段落共存。
- 完整的 `PAGE` 和 `NUMPAGES` 域可作为一项插入或删除审阅。缓存文字、域指令、起止标记及锁定状态一起保存，紧邻的普通标签保留。比较摘要可显示域名。
- 两个包中的同名关系可以指向不同徽标。比较读取实际图片部件，修订稿为旧图分配本地关系，保留新图以及周围未改内容。摘要显示两张缩略图。已验证 PNG，旧图导入支持 PNG、JPEG、GIF。接受或拒绝后，保存仅清理所选修改使其失去引用的图片关系和部件。
- 浏览器用同一个挂载编辑器比较、下载、重开、拒绝、撤销和接受。LibreOfficeDev 分别导出原稿、新版、修订稿、接受稿和拒绝稿的两页 PDF。拒绝稿逐页显示页码 1、2 和旧红色徽标，接受稿两页都显示总页数 2、新蓝色徽标及新增行。另存修订稿后，有效页眉仍含原生插入、删除和两张图片。
- 此阶段验证了对应节引用的往返和保存前的原生撤销。下文记录了后续对节引用增删、跨段及嵌套域、页眉表格的扩展。此次 Office 桌面互操作使用 LibreOfficeDev。

[上游比较内核](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/docx-engine/src/compare-story.ts) · [五格式证据](upstream-review-2026-12-03.md)

## 比较设置和注释正文

“审阅 → 比较设置”控制按字词或字符生成修订，以及是否比较大小写、空白、脚注和尾注正文。两份文件的副本通过本地选择器或现有 MCP 操作读入。字符模式按完整字素比较中文及复合表情。忽略空白时，修订稿仍保留新版的实际空格。

比较按正文锚点匹配两份文件中的脚注和尾注。两份文件可以使用不同的注释编号和部件条目顺序。同一处正文和注释内容可以一起比较。注释中的文字和整段通过原生修订写入对应部件，同号脚注与尾注各自独立。保留现有的分隔符和引用。浏览器用例在同一挂载编辑器接受或拒绝两类注释、撤销，并保存重开核对两种结果。独立引擎用例验证编号互换以及禁用注释比较。新增或删除正文注释锚点仍需匹配相应的部件条目。

“移动”选项识别正文里移到另一处的整段，以及只在一处删除、另一处插入的至少四个词的片段。中文连续文字按词切分。只读结果显示来源和目标段落，独立 DOCX 使用成对命名的 `w:moveFrom` 和 `w:moveTo`。审阅一端会同时处理另一端，两端共用一次撤销。浏览器分别接受、拒绝跨段移动的文字，并检查保存重开的两种段落顺序。

## 嵌套域与跨段域

对应页眉和页脚中的复杂域可以包含其他域。修订稿把内外层指令、缓存文字和域标记作为一个整体审阅。跨段目录域的段落边界也随审阅决定一起恢复。包级回归验证了嵌套的条件域和页码域、两段改为三段的目录域，以及已有 Word 文档在目录缓存内的单独修订。

挂载界面按外层条件域的缓存显示结果。位于条件中的页码只参与指令，位于结果中的页码按页显示。跨段域保留各段的显示位置。浏览器在同一个编辑器中拒绝目录域、撤销、用审阅菜单接受并保存重开。

### 页眉页脚内的表格

比较摘要显示表格每行的单元格内容。对应单元格的文字和整行增删可在独立修订稿中审阅。嵌套表中的文字也可修改，已有合并和网格宽度可保留。浏览器用一个金额从 120 改为 150 并增加一行的页眉，验证了只读摘要、拒绝、撤销、接受、保存和重开。整列与合并区域的后续覆盖见下方记录。

## 节引用与续前节

在两份 DOCX 之间，默认页、首页和偶数页可以各自创建或移除页眉、页脚引用。比较面板显示原来和现在的引用状态，也比较各节实际显示的内容。即使两节显示相同文字，从“续前节”改为显式引用也会计入一项更改。独立修订稿按节审阅，其他仍使用同一页眉的节可继续使用原部件。

文字、图片和段落使用 Word 原生修订。Word 的旧节属性无法记录此前的页眉页脚引用。TandemFolio 在待审阅的页眉页脚中保存可忽略的 `mc:AlternateContent`，用于恢复节之间的确切关系。接受或拒绝后，保存写入普通节引用，并清理已解除引用的专用部件。原生撤销可在保存前恢复决定。[Word 旧节属性](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.previoussectionproperties?view=openxml-3.0.1)

打包 Chromium 验证了相同页眉文字的链接变化、单项拒绝、撤销、界面接受、保存及重开，也验证了纯图片页眉在拒绝时从画布消失。LibreOfficeDev 实际渲染两页样本，接受“续前节”后两页均显示 Team edition，拒绝后第二页恢复 Local edition。用 LibreOfficeDev 重新另存待审阅稿，文字修订保留，节链接的补充记录会被移除。需要完整审阅节链接时，应先在 TandemFolio 中作出决定。本轮未验证 Microsoft Word 桌面版。

节末段落本身有文字修订时，节引用和段落文字可以分别审阅。整张页眉表格的插入或移除使用逐行原生修订，审阅移除最后一行时一并移除空表格。

### 普通正文表格同时增删行列

比较使用显式网格宽度与单元格文字，按照原有顺序匹配保留列，再按这些列匹配行。例如，清单可以在增加税额列和新商品行的同时把旧商品价格从 20 改为 25。修订稿包含独立的原生行、列和文字修订。单独处理整列会调整网格和宽度。无法确定保留列位置时，独立导出会报告不支持。

回归覆盖增加和删除列的两个方向、同一次比较中增加及删除不同的行、改写保留列的文字，以及接受、拒绝、撤销和重开后的单元格与网格宽度。[上游表格比较](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/docx-engine/src/compare-story.ts#L1286)

本轮 DOCX 引擎及渲染器通过 2,855 项测试，1 项本机样本用例跳过。打包宿主通过 14 个比较与审阅场景，其中包含用界面接受税额列、商品行和改价，再用 MCP 撤销、重做和保存，重新读取下载文件核对单元格与列宽。工作区及引擎类型检查、操作清单、五格式包体预算与真实 stdio MCP 冒烟通过。

### 合并单元格与嵌套正文表格

两稿具有相同合并布局时，比较可以标出横向或纵向合并单元格内的文字变化。嵌套表中的改价会出现在只读摘要中。修订稿可以同时记录外层说明和深层金额的修改，也可以记录内表整行的增加和移除。界面与 `docx.revision.apply_decision` 共用挂载文档的审阅和撤销。接受或拒绝部分修改后，保存会保留剩余作者记录、未修改的段落 XML、行属性和网格宽度。

Chromium 在包含合并父单元格的报价单中，将 120 改为 150。测试逐条接受并保存，核对文件中仍有一条待审修订，然后撤销、通过界面拒绝全部，并另行通过 MCP 接受全部。两种结果都重新打开核对，两个输入的内容完整。三层嵌套、整行审阅和同一关系编号指向不同超链接的情况由文档引擎与挂载编辑器回归覆盖。保留列发生移动、合并区域本身变化、以及嵌套表中需要跨包导入媒体，仍需分别验证。[上游表格比较](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/docx-engine/src/compare-story.ts)

### 页眉表格的列与合并区域

页眉及页脚里的普通矩形表可把一整列作为一条修订处理。增加税额列和改写单价时，拒绝该列会移除每行的税额单元格、对应网格列，并调整等于网格总宽的表格宽度。单价保持待审。增加和删除列的两个方向都核对了接受及拒绝后的文件。打包 Chromium 通过 MCP 单独拒绝税额列、撤销，再从审阅工具栏接受全部并保存重开。

在两稿显式网格及行数相同的表格内，横向或纵向的合并与拆分可以通过原生行修订表示。跨行合并所覆盖的行一起审阅，以保留起始单元格和所有延续单元格。正文与页眉均验证了接受、拒绝和保存重开后的布局。正文只作行审阅时，保存保留原有列宽、未改行的 XML 及自动布局。跨越新增或删除列的合并区域仍单独跟踪。

这组表格修改通过 2,862 项 DOCX 引擎及渲染器测试，1 项依赖本机样本而跳过。打包 Chromium 通过 17 个场景。LibreOfficeDev 将原版、新版、接受稿和拒绝稿分别导出为一页 PDF。逐词核对文字和页面坐标，精度为 0.1 磅，拒绝稿与原版一致，接受稿与新版一致。此次桌面验证使用 LibreOfficeDev。

### 向页眉或页脚插入图片

在“插入 → 页眉／页脚 → 插入图片”选择本地 PNG、JPEG 或 GIF，会把图片放在正文光标所在节的默认页眉或页脚开头。在页面上双击页眉或页脚，也可给正在显示的首页或偶数页版本插图。每张新图片独占一个段落。MCP 的 `docx.header_footer.insert_image` 接受节序号、页型、宽高和对齐方式，复用现有文件分块传输。界面和 MCP 共用同一个文档与原生撤销历史。

只插图时，保存保留既有文字、页码域、表格和徽标的 XML。对继承的页眉或页脚加图时，会复制内容及部件关系，再为目标节创建独立引用。两节尚未保存的不同文字也能分别保留。测试覆盖不同目录下的原徽标与关系、重复绘图编号、先改文字再插图和反向编辑顺序，以及分散在两个段落的图片对齐。

这轮 DOCX 引擎和渲染器通过 2,866 项测试，1 项本机样本跳过。18 个打包 Chromium 场景通过，其中插图场景从空页眉开始，通过界面与 MCP 各加一张图，逐步撤销、重做，保存并重开核对尺寸和右对齐。独立的 LibreOfficeDev 两页 PDF 各保留“Internal”和正确的页码。第一页有零张图，第二页有一张图，符合后续节独立加图的结果。此次没有验证 Microsoft Word 桌面版。[上游页眉页脚编辑](https://github.com/genspark-ai/genoffice/pull/2935) · [图片关系修复](https://github.com/genspark-ai/genoffice/pull/2976)

### 列数变化的合并表格与内表段落

当两稿具有可核对的原生网格、列数不同，且表中有合并单元格时，比较保留旧表及新表各自的网格，并用 Word 行修订标记两版。例如给报价表增加税额列、同时扩大合并标题，接受全部后只留下三列新版，拒绝全部后只留下两列原版。此时按行审阅，无法把穿过合并标题的税额列单独作为一条列修订。[上游表格比较与回退](https://github.com/genspark-ai/genoffice/blob/8f3030834e8363bcd59b6a94b1727f9b90c0a5d1/packages/docx-engine/src/compare.ts)

正文表格及嵌套单元格的整段增删可以通过现有审阅命令处理。若单元格在明细表前增加条款、在表后删除另一段，接受或拒绝后的段落数和明细表的阅读位置各自与对应原稿一致。保存按源段落定位，保留相邻段落 XML。单独接受一个段落末尾的修订会保留其他作者的文字修订。解决空段后再调整行高，也会保存其他待审段落的作者和修订编号。

本轮 DOCX 引擎和渲染器通过 2,873 项测试，1 项本机样本跳过。打包 Chromium 通过 20 项比较与审阅场景。LibreOfficeDev 分别将跨列合并表和三层嵌套表的原稿、改稿、接受稿及拒绝稿导出为 PDF。八个输出均为一页，两组接受稿与改稿、拒绝稿与原稿的逐词文字和页面位置在 0.1 磅精度下一致。此轮桌面验证使用 LibreOfficeDev。

## 12 月 3 日快照的比较与逐项审阅

比较器、界面和 `docx.document.compare` 共用批注、域和文本框三个选项。独立修订稿从第二份文件写出，第一份和第二份原件均保留。匹配到的 Word 文本框在 DrawingML 和 VML 两种表示内写入同一项修订。域可以比较指令及缓存结果。选择忽略某类内容时，域和文本框沿用修订版的内容，批注连同锚点从导出副本移除。保留批注时带入修订版的批注及范围。

`docx.revision.list` 可分页读取当前审阅顺序、作者和可用的原生记录 ID。`docx.revision.apply_decision` 支持 `scope: "index"`，按列表位置审阅一项。界面审阅列表和 MCP 使用同一 ProseMirror 事务，可撤销。受保护对象中的其他作者记录和未改包部件继续随文件保存。不能安全导入的跨包结构沿用原有的显式失败处理。
