# PDF 基础功能同步记录

首轮比较范围是社区版 `f2c3d087..91a9ae18`，后续按[五格式迁移表](upstream-review-2026-12-03.md#12-月-4-日按表顺序续迁)对齐到已审查的 `8f303083`。下表关联首轮入口与回归测试。附件、量距、编号及表单的验收记录在文末。

| 已迁移行为 | 上游 PR | 本地回归 |
| --- | --- | --- |
| 在“编辑 → 链接”拖出区域，指定网址或本文页码。Agent 使用 `pdf.drawing.add/update`，两种入口共用待保存绘图及撤销历史。 | #2192、#578 | `operation-registry.test.ts`、`save-pdf.test.ts`、`link-layer.test.ts`、`pdf-community.spec.ts` |
| 评论侧栏可按正文及回复检索整份文档，定位原页、打开原评论线程。深层回复使用迭代展开。便利贴写入原生外观和弹窗正文，编辑后同步更新。 | #2193、#1422、#1674 | `comments-panel.test.ts`、`annotations.test.ts`、`save-pdf.test.ts`、`pdf-community.spec.ts` |
| 跨多个文本片段的选区按可见行生成四边形；保留混排和超长选区的合理边界。跳过无效标记坐标。 | #269、#1342、#600 | `annotations.test.ts`、`save-pdf.test.ts` |
| 文字提取保留缺少几何数据的文字；分清清单和段落、保留 CJK 字体与颜色，并修正重开文字覆盖预览和表单文本框原生撤销。 | #1423、#2501、#1729、#307、#306、#328、#344、#417、#2572、#942 | `search.test.ts`、`doc-font.test.ts`、`color-runs.test.ts`、`text-edit-reopen-preview.test.ts`、`key-nav.test.ts` |
| 页面提取与删除去重，重新排序要求每个原页恰好出现一次。合并多页到一张时保留旋转方向、位置和矢量文字。打印范围拒绝无效或空白范围，清理供打印使用的图像。 | #3002、#2789、#2823、#866、#428、#1421、#1067 | `save-pdf.test.ts`、`print.test.ts` |
| 损坏的单页显示提示，仍能阅读、搜索其他页并按原页号定位。移交渲染用字节后仍可判断 XFA 表单，签名库跳过无法组成坐标对的条目。 | #2368、#2413、#2415、#1419 | `damaged-pages.test.ts`、`damaged-pdf-open.test.ts`、`open-document.test.ts`、`browser-signature-library.test.ts` |
| 从现有页面图像导出入口下载 JPG 或 PNG，以相应的格式编码并保留显示页码。 | #2328 | `browser-image-export.test.ts` |
| 添加校对插入符或闭合多边形，保存为有原生外观的 Caret / Polygon；重开后可选中并删除。 | #2245 | `save-pdf.test.ts`、`operation-registry.test.ts` |
| 调整已有文字时保留原来的 PDF 标准拉丁字体和字重／斜体。支持选中并替换跨行断词的行末连字符。纯阿拉伯文或希伯来文可按输入顺序从已保存文件提取，保留组合标记和局部样式。 | #2571、#2830、#2832 | `browser-text-native-operations.test.ts`、`pdf-community.spec.ts` |
| 放大扫描页面时平滑图像；缩放上限提升到 800%，单页画布最多 4,800 万像素，单边上限 32,767 像素，超长横幅或竖版图纸也能显示。文字层仍使用所选缩放比例。 | #2829、#431 | `pdf-community.spec.ts` 在真实画布取样，校验放大后图像过渡、画布面积与可选文字 |

先前已接入的书签、波浪下划线、已保存标记的增删回复以及打印对话框见[格式能力清单](pdf-capability-inventory.md)。永久涂销、证书签名和跨文件比较各有独立的文档及宿主要求。当前浏览器测试使用 Chromium 和 PDF.js，未执行 Acrobat 桌面互操作检查。

## 嵌入文件

“视图 → 附件”可列出 PDF 内的文件，添加任意类型的本地文件，导出原始字节，移除文件或撤销待保存的移除。Agent 可分页读取清单。添加文件沿用会话内的分块传输，模式、撤销历史与保存均属于当前挂载的 PDF 编辑器。树键和显示文件名分别处理，原有描述、命名目标及其余关联文件在保存后保留。分层附件树可读取和导出，当前写入范围为平面名称树。[上游附件面板](https://github.com/genspark-ai/genoffice/pull/2250)

打包 Chromium 测试从界面和 MCP 分别添加文件，交叉移除和撤销，逐字节比对独立下载和保存重开后的附件。真实 stdio MCP 测试覆盖跨会话读取拒绝及同一请求的重复投递。

## 比例量距与连续编号

在“注释 → 测量”里拉出一条已知长度的线，输入实际长度和单位，同一份文档后续画线即可沿用比例。`pdf.measure.add` 和 `pdf.measure.update` 使用原始页坐标。调整待保存的线段时按它原有的比例重新计算。保存后，每条线是带两个端点、读数和打印外观的 PDF Line 注释。校准比例属于本次编辑会话。重开后保留读数，新的测量需要重新校准。[上游量距](https://github.com/genspark-ai/genoffice/pull/2252)

“页面 → Bates 编号”和 `pdf.document.apply_bates` 可指定前缀、起始号、补零位数、字号、颜色、六种位置及页码范围。连续编号按当前可见页序形成一批可检索的正文，原生撤销一次即可移除整批。打包宿主用三页文件测试了页序调整、裁切、旋转和自定义页面单位，独立读取保存结果时，前两页分别出现 `CASE-098`、`CASE-099`，第三页保留原文。[上游编号](https://github.com/genspark-ai/genoffice/pull/2247) · [上游页位修正](https://github.com/genspark-ai/genoffice/pull/2998)

## 交互表单设计

“表单设计”支持点放或拖放文本、日期、复选、单选、下拉和未签名的签名字段，支持多选移动和调整大小。“填写表单”与 MCP 通过同一个字段目录填写。新建字段可设置字段名、默认值和适用的类型属性。已有控件可调整位置、大小和必填／只读标志，也可移除。删除单选组内的一个控件会同步更新选项并保留其他控件。已有签名受保护，XFA 表单及加密 PDF 的字段设计停用。[上游表单设计](https://github.com/genspark-ai/genoffice/commit/1ca5e9adfc1807a158db19741eff825dba9ab757) · [上游已有字段编辑](https://github.com/genspark-ai/genoffice/commit/ab429d0e4cf533a8457f8721650837c98592baa9)

使用 `pdf.form.list_widgets` 分页取得本次挂载的控件 ID，再创建、修改、移动或移除控件。保存时写入原生 AcroForm、Widget、字段选项和值。日期框识别四种已声明的格式，界面及 MCP 共用日期校验。字段设计与填写都用原有撤销和保存路径。原生读写测试同时核对旋转页上的坐标、单选值及未改的已有字段。打包宿主覆盖由界面放置、MCP 改名与填值、界面撤销、保存和重开。[字段操作协议](../protocol/live-session.md#pdf-form-design)

12 月 7 日，pypdf 从打包宿主保存的表单中读回必填的 `Recipient`、日期 `2024-02-29`、选项 `South` 和移动后的复选框坐标。PDFium 分别启用和关闭注释渲染，核对三条线的可见范围，其中包含使用中文单位的 `6.00 米`。同轮还验证了 MCP 替换页面能从本会话读取暂存字节，并可通过现有原生撤销恢复原页。

## 12 月 3 日快照的批量表单设计

在表单设计中按 Shift 多选控件，可逐页执行六方向对齐、水平或垂直分布、等宽、等高或等尺寸。按可见页面坐标计算，支持旋转、裁剪和 UserUnit。同页首个选中控件提供参考尺寸。复制为新字段分配独立名称，同组选中的单选按钮在副本中仍为一组。

`pdf.form.arrange_fields`、`pdf.form.duplicate_fields` 和 `pdf.form.detect_fields` 共用挂载编辑器的待保存 AcroForm 状态，一次批处理占一个撤销步骤。自动识别根据 PDF 的文字、下划线、方框和标签间距推断字段，跳过已有区域，每次最多新增 300 个。支持按原始页索引扫描指定页。纯扫描图需要另行处理。
