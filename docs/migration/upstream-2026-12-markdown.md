# Markdown 基础功能同步记录

对照社区版 `f2c3d087..91a9ae18`，沿用格式自己的 TipTap 编辑器、历史、文件授权和保存路径。

| 已迁移行为 | 上游 PR 或来源 | 本地回归 |
| --- | --- | --- |
| 纯文本与富文本粘贴识别行内和块级公式。保留富文本格式、代码内的公式字面量、转义美元符号和普通货币。 | #390、#492、#1219 | `math-clipboard.test.ts`、`strict-math-tokenizer.test.ts` |
| 代码跨度可和加粗、斜体等标记组合，通过 `markdown.text.set_marks` 及原生历史保存重开；保留反引号边界、字面 HTML 和实体。 | #472、社区版的 `inlineTokens` 和 `markdownEscape` | `operation-registry.test.ts`、`entities-inline-html.test.ts`、`serializer-marks.test.ts` |
| 编辑已有块时采用原文的列表标记、代码围栏、缩进、强调和硬换行样式；未修改的可匹配原文块沿用已有逐块保存路径。 | #431、#657、#1159、#2035 | `markdown-style.test.ts`、`markdown-nodes.test.ts` |
| 含链接的图片、标题/清单/表格中的行内图片、尺寸及转义元数据可往返；保留已编码本地图片路径及字面百分号。DOCX 导出支持段落或标题中的行内图片。 | #863、#2204、社区版行内图片实现 | `inline-image.test.ts`、`slash-and-image.test.ts`、`docx-export.test.ts` |
| 打开另一份文件后光标停在首个可编辑位置。打印使用 2 cm 页边距，保留高亮颜色及图片，表格仍可逐行分页。 | #783、#260、#2430 | `markdown-nodes.test.ts`、`print-html.test.ts` |
| 另存为时，可复制引用式图片和说明中嵌有链接的图片，保留标题、引用拼写及 CRLF 换行。HTML 图片只改写实际的 `src` 属性，支持含引号的属性、数字实体和授权文件。 | 本地另存为回归，配合 #863、#2204 | `asset-save-plan.test.ts` |
| 从工具栏或 `markdown.document.export_docx` 导出 Word 原生脚注。按正文首次引用顺序编号，同一标签后续引用指向原脚注。多段脚注保留强调与块结构。重复定义、未使用的定义及缺失的引用保留可读内容。 | #2213 的脚注语义，本地适配现有 DOCX 引擎 | `docx-export.test.ts`、`release-markdown.spec.ts` |

原文视图、脚注和高亮的界面、MCP 和保存证据见[格式能力清单](markdown-capability-inventory.md)。浏览器端执行当前单文档授权，跨文件 Wiki 索引、反向链接和图谱另属文件库功能。

LibreOfficeDev 将两次引用同一标签的导出文件排版为一页，正文均显示编号 1，页底只出现一条脚注。DOCX 编辑器可在带重复引用的段落内编辑并保存，书签仍包住原生引用，NOTEREF 保留其上标缓存。

### 带超链接的原生 Word 脚注

含链接的普通文本脚注可包含多个段落和局部粗体。外链写入 `word/_rels/footnotes.xml.rels`，与主文档独立分配关系编号；已有图片等关系可与新增链接共存。在 DOCX 编辑器改写链接之前的文字后，链接标签和目标保留。脚注的东亚字体与拉丁字体可分别继承。列表、图片及其它复杂内容的后续支持见下节。覆盖导出、重新解析、编辑和再次保存的回归在 `docx-export.test.ts`、`notes.test.ts` 和 `release-markdown.spec.ts`。LibreOffice 将含重复引用的文件导出为一页 PDF，两处注号均为 1，脚注内的 PDF 链接指向完整查询地址。

### 复杂脚注、分页 PNG 与原文查询

Word 导出沿用挂载编辑器的文档和现有 DOCX 写入器。首次引用生成原生脚注，多次引用指向同一注号。脚注可含有序或嵌套列表、引用、代码、表格、行内或独立公式及段落中的配图。表格里的链接与脚注配图各自从脚注部件解析。正文和脚注引用相同图片时共用一份媒体。无法读取的图片保留替代文字，列表和表格单元格内的行内图片也沿用替代文字。未知公式保留 LaTeX。脚注里的嵌套引用保留标签。社区版提供 Markdown 脚注语义，原生 Word 映射由本地实现。[社区脚注](https://github.com/genspark-ai/genoffice/commit/7030bc7c2c3ba5bc4ad30be0dc4ed4b181e0f4a8)

工具栏的「导出分页 PNG」与 `markdown.document.export_png` 下载一份 `<文件名>-pages.zip`，内含按页编号的 PNG。A4 页为 1587 × 2245 像素，分辨率标记为 192 DPI，四边页边距约 2 cm。浏览器对当前文档的打印副本进行分栏排版，跨页长段落保留行序。全部页面编码成功后才触发下载。截图读取已加载且允许读取的图片，无法读取的图片显示替代文字。[社区分页图片导出](https://github.com/genspark-ai/genoffice/commit/143e1adad2e63afb520b1f96c17cee978aa93d2d)

`markdown.document.get_source` 按 UTF-16 偏移返回与当前保存内容一致的原文，包括原始 BOM、换行和 YAML。`markdown.outline.list` 返回标题文字、层级及编辑器位置。两项查询共用当前挂载编辑器，可以读到界面里的未保存修改与撤销结果。[协议参数](../protocol/live-session.md#markdown-source-outline-and-page-exports)

`docx-export.test.ts` 覆盖独立脚注部件、原生编号、媒体与再次保存。`release-markdown.spec.ts` 用打包的 Chromium 编辑器验证工具栏、MCP、撤销、保存原始字节和跨页像素。LibreOfficeDev 将导出的 DOCX 排为一页。两处引用均为 1，页底列表从 7 起，后面的表格、两条外链、配图和公式均保留。Pillow 读取六张分页图片，每张为 1587 × 2245 像素，分辨率约为 192 DPI。第二页编码失败的浏览器用例验证了界面报错，下载数为零。桌面 Microsoft Word 尚未实测。

## 12 月 3 日快照的块链接与阅读主题

功能区与快捷键可复制当前块的链接，`markdown.block.copy_link` 将同一个链接直接返回给调用方。标题按文字定位，普通段落在行尾写入稳定的 `^id`，表格、引用、代码块等在后一行写入标记。已有标记会复用。保存重开仍可按块定位；第一次分配标记可通过原生历史撤销。点击当前文件中的块链接可跳回目标。

纸张主题有默认、Notion Light、Notion Dark、Drake Dark、Blubook、Nord 和 Newsprint。功能区和 `markdown.view.set_theme` 共享本地阅读首选项。切换只影响显示，文档内容和历史保持原样。
