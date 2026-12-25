# `@ooxml-inspector/docx` 功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持` · `— 无独立门面`

本表仅反映当前主干的实现现状，按独立规范模块拆行，同时对照 **Part Model** 与 **Facade** 两层。

> 概览（共 18 个模块）：
> - **Part Model**：`✅ 6` ｜ `🟡 8` ｜ `⬜ 4`
> - **Facade**：`✅ 2` ｜ `🟡 3` ｜ `⬜ 9` ｜ `— 4`

- 总览：[./README.md](./README.md)
- 模块设计：[../design/docx/README.md](../design/docx/README.md) · [Facade 专项设计](../design/docx/facade.md)

## 主文档与元数据

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 主文档入口与根声明（`document` / `conformance` / 背景颜色） | ✅ | ✅ | `FDocument` 按关系打开 Strict 与 Transitional，提供诊断与按需 XML Tree。背景绘图仅跳过 |
| 核心属性（`core`） | ✅ | — | `parts.coreProperties()` 按需访问 OPC 模型 |
| 扩展属性、字体表与 Web 设置（`app` / `customProperties` / `fontTable` / `webSettings`） | 🟡 | — | `parts.appProperties()`、`parts.customProperties()` 和 `parts.fontTable()` 按需读取文档属性与字体声明。`webSettings` 尚未建模 |

## 正文流、段落与表格

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 正文结构（`body`） | 🟡 | ✅ | `body` 区分缺失与空正文。`blocks()`、`paragraphs()`、`tables()` 保留直属块顺序，`text()` 仅连接顶层段落；Part Model 保留块级 `w:sdt`，门面跳过控件。文档内 `w:customXml` 和 `altChunk` 尚未建模 |
| 段落与文本片段（`p` / `r` / 超链接 / 书签 / 域） | 🟡 | 🟡 | 保留核心属性、行内控件及其他行内声明。`FParagraph.styleId` 读取直接样式，`text()` 展开片段兼容分支、链接与已有域结果，跳过控件、绘图和修订，不求值域 |
| 表格（`tbl` / `tblGrid` / `tr` / `tc`） | 🟡 | 🟡 | `rows()`、`cells()` 与 `blocks()` 保留嵌套层级。单元格 `text()` 只连接直属段落，`gridSpan` 省略时补 1，不推导纵向合并区域或布局；`sdtRows`、`sdtCells` 保留控件与位置，门面只取直属行和格。表/行直属修订与 `tblPrEx` 尚未建模 |

## 版面、样式与编号

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 节、设置与页眉页脚（`sectPr` / `settings` / `hdr` / `ftr`） | 🟡 | 🟡 | `sections()` 按序收集显式节属性。`header()` 与 `footer()` 按指定页别加载首条匹配引用，不推导页别或跨节继承 |
| 样式与编号（`styles` / `numbering`） | 🟡 | ⬜ | 按需读取默认属性、潜在样式、四类样式、条件区域、抽象编号、级别与实例覆盖。跳过图片载荷，不计算样式继承或编号文本 |
| 主题（`theme`） | ✅ | — | `parts.theme()` 按需读取 DrawingML 主题，不推导文档中的最终颜色 |

## 协作、审阅与注释

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 批注与现代线程批注（`comments` / `commentsExtended` / `commentsIds` / `commentsExtensible` / `people`） | ✅ | ⬜ | 按需读取五份 Part，保留批注块、块级和行内锚点、回复与完成声明、持久标识及人员，不组装线程或解析引用 |
| 修订记录（`w:ins` / `w:del` / `w:moveFrom` / `w:moveTo` / `*PrChange` / `tblGridChange`） | 🟡 | ⬜ | 保留块级与行内修订、移动范围、删除文字与域指令、段落标记、行与单元格修订及八处原声明快照；表/行直属修订、`tblPrEx`/`tblPrExChange` 与 `numPr/ins` 暂未建模（可经 `xmlDocument()` 检查）。无接受或拒绝修订视图 |
| 脚注与尾注（`footnotes` / `endnotes`） | ✅ | ⬜ | `parts.footnotes()` 与 `parts.endnotes()` 按需读取注项与块内容。保留行内引用和标记、文档与节级属性，不解析引用或计算编号 |

## 图形、图表与嵌入对象

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 行内绘图、浮动锚点、图片与图表（`drawing` / `inline` / `anchor` / `pic` / `chart` / `chartEx`） | 🟡 | ⬜ | 保留定位、五类环绕与两处对象位 MCE。按正文全部分支经 `.parts.*` 读取嵌入图片、普通与扩展图表及图表样式和配色；SVG 原图关系保留在 `blip.extLst` 中（`embeddedPictures()` 仅枚举外层图片的嵌入引用）；尚未建模形状与文本框（`w:txbxContent`） |
| SmartArt 图示（`diagram`） | ⬜ | ⬜ | 共享解析层已支持，DOCX 侧未接入 |
| 嵌入对象与旧式图形（`OLE` / `VML` / `w:pict` / `embeddings`） | ⬜ | ⬜ | 未建模，嵌入部件可通过 `rawPackage` 读取，正文旧式标记可通过所属 Part 的 `xmlDocument()` 检查 |

## 结构化模板、公式与扩展

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 内容控件与自定义 XML（`w:sdt` / `customXml`） | ✅ | ⬜ | 四种位置均保留控件属性、结束字符属性与可嵌套的缓存内容。`parts.customXml()` 按关系顺序读取数据项和可选属性，不求值 XPath 或更新绑定 |
| 数学公式（OMML：`m:oMath` / `m:oMathPara`） | ⬜ | ⬜ | 未建模，可通过所属 Part 的 `xmlDocument()` 检查 |
| 其余可选部件与扩展（`glossary` / `vbaProject` / `altChunk` / `stylesWithEffects`） | ⬜ | — | 未建模，独立部件可通过 `rawPackage` 读取 |
