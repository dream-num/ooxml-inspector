# `@ooxml-inspector/docx` 模块总体设计

`@ooxml-inspector/docx` 是面向程序化读取、单元测试、评测与导出检查的 Word（`.docx`）只读检查入口。打开文档时按包根关系定位主文档，读取根声明、背景颜色、正文段落、表格、节属性、内容控件、修订与绘图声明。字体表、自定义 XML、文档属性、样式、编号、设置、脚注、尾注、批注、页眉页脚、主题、图片与图表按需访问。未建模内容可经各 Part 的 XML Tree 检查。

- [整体架构](../architecture.md) · [规范术语](../../../CONTEXT.md) · [功能地图](../../status/docx.md)
- [XML 底座](../xml.md) · [OPC 容器](../opc.md) · [DrawingML 共享层](../drawingml/README.md)
- [样张清单](../../../packages/docx/tests/fixtures/README.md) · [规范与实测档案](../../research/README.md)

## 1. 三层检查视图与职责边界

```mermaid
flowchart TB
    entry["src/index.ts（最小公开导出面）"]
    facade["src/facade/document（FDocument、正文块与分节）"]
    parts["src/parts/document、styles、numbering、settings、notes、comments、header-footer、metadata"]
    common["src/common 与 src/errors.ts（命名空间、词法、Part 基础字段与错误）"]
    entry --> facade
    entry --> parts
    facade --> parts
    facade --> theme["DrawingML 主题、图表与样式解析器"]
    parts --> shared["src/parts/shared（块、段落、文本片段、表格与节属性读取器）"]
    shared --> drawing["DrawingML 图形、图片与非视觉属性读取器"]
    shared --> common
    parts --> common
```

- **Facade** 通过 `FDocument` 组织包级关系、主文档、样式、编号、设置、脚注、尾注、批注、页眉页脚、主题、图片、图表、字体表、自定义 XML 与文档属性。`PartStore` 按解析器与路径复用成功加载的 Part，按路径聚合诊断。
- **Part Model** 用 `readXmlBytes` 流式读取单个 Part，保留已建模声明与省略态。`PartParseContext` 收集该 Part 的诊断。常规子元素只含只读数据，不持有 `XmlNode`。
- **XML Tree 与 OPC** 通过 `xmlDocument()` 查看未建模内容和源码切片，`rawPart` 与 `rawPackage` 提供底层字节与关系图。未建模位置的 `mc:AlternateContent` 整体跳过，不选择生效分支。

## 2. Part Model 按需加载与缓存

| OOXML Part（常见路径） | 顶层类型 | 访问入口 | 加载时机与缓存 |
| --- | --- | --- | --- |
| `word/document.xml` | `DocumentPart` | `doc.parts.document` | 打开时沿 Transitional 或 Strict 的包根 `officeDocument` 内部关系定位并解析，交给 `PartStore` 登记 |
| `word/styles.xml` | `StylesPart` | `doc.parts.styles()` | 首次调用沿主文档的 `styles` 内部关系加载，由 `PartStore` 缓存 |
| `word/numbering.xml` | `NumberingPart` | `doc.parts.numbering()` | 首次调用沿主文档的 `numbering` 内部关系加载，由 `PartStore` 缓存 |
| `word/settings.xml` | `SettingsPart` | `doc.parts.settings()` | 首次调用沿主文档的 `settings` 内部关系加载 |
| `word/footnotes.xml` | `FootnotesPart` | `doc.parts.footnotes()` | 按主文档变体的 `footnotes` 内部关系加载脚注 |
| `word/endnotes.xml` | `EndnotesPart` | `doc.parts.endnotes()` | 按主文档变体的 `endnotes` 内部关系加载尾注 |
| `word/comments.xml` | `CommentsPart` | `doc.parts.comments()` | 按主文档变体的 `comments` 关系加载批注 |
| `word/commentsExtended.xml` | `CommentsExtendedPart` | `doc.parts.commentsExtended()` | 按 2011 `commentsExtended` 关系加载回复与完成声明 |
| `word/commentsIds.xml` | `CommentsIdsPart` | `doc.parts.commentsIds()` | 按 2016/09 `commentsIds` 关系加载标识对应表 |
| `word/commentsExtensible.xml` | `CommentsExtensiblePart` | `doc.parts.commentsExtensible()` | 按 2018/08 `commentsExtensible` 关系加载扩展属性 |
| `word/people.xml` | `PeoplePart` | `doc.parts.people()` | 按 2011 `people` 关系加载人员 |
| `word/header1.xml` | `HeaderPart` | `doc.parts.header(rId)` | 按主文档的 `header` 内部关系标识加载，同路径跨节复用 |
| `word/footer1.xml` | `FooterPart` | `doc.parts.footer(rId)` | 按主文档的 `footer` 内部关系标识加载，同路径跨节复用 |
| `word/theme/theme1.xml` | `ThemePart` | `doc.parts.theme()` | 首次调用沿主文档的 `theme` 内部关系加载，直接复用 DrawingML 的 `parseThemePart` |
| `word/media/image1.png` | OPC `Part` | `doc.parts.embeddedImage(source, rId)`、`embeddedPictures()` | 前者按指定来源定位，后者枚举正文内嵌图片。均不读图片字节 |
| `word/charts/chart1.xml` | `ChartPart` | `doc.parts.charts()` | 首次调用沿正文的 `chart` 关系读取 |
| `word/charts/chartEx1.xml` | `ChartExPart` | `doc.parts.chartExs()` | 首次调用沿正文的 2014 `chartEx` 关系读取 |
| `word/charts/style1.xml` | `ChartStylePart` | `doc.parts.chartStyle(chart)` | 按图表自身的单值关系读取 |
| `word/charts/colors1.xml` | `ChartColorStylePart` | `doc.parts.chartColorStyle(chart)` | 按图表自身的单值关系读取 |
| `word/fontTable.xml` | `FontTablePart` | `doc.parts.fontTable()` | 按主文档的 `fontTable` 内部关系加载 |
| `customXml/item1.xml` | `CustomXmlItemPart` | `doc.parts.customXml()` | 按主文档的 `customXml` 关系顺序加载，保留重复引用，无关系时返回空数组 |
| `customXml/itemProps1.xml` | `CustomXmlPropertiesPart` | `item.properties` | 加载数据项时沿该项的 `customXmlProps` 关系读取 |
| `docProps/app.xml` | `AppPropertiesPart` | `doc.parts.appProperties()` | 包根的 `extended-properties` 或 Strict `extendedProperties` 关系 |
| `docProps/custom.xml` | `CustomPropertiesPart` | `doc.parts.customProperties()` | 包根的 `custom-properties` 或 Strict `customProperties` 关系 |
| `docProps/core.xml` | `CoreProperties` | `doc.parts.coreProperties()` | 首次调用沿包根核心属性关系加载，由 OPC `Package` 缓存。缺少关系时返回 `undefined` |

各路径均由关系目标决定，不猜测文件名。与 PPTX 入口一致，主文档使用首条匹配的包根关系。主文档解析器同时返回根命名空间对应的关系命名空间，供 `FDocument` 选择 [Strict 或 Transitional 的完整关系类型](../../research/docx/styles-and-numbering.md#part-与关系)，不受 `w:conformance` 影响。样式、编号、设置、脚注、尾注、批注相关的五份 Part、字体表与主题仅匹配主文档的出向关系，各至多一条，缺失时返回 `undefined` 并缓存此结果。页眉页脚只检查传入的关系标识，不遍历节或校验其他目标。

每个 Part 按自身根命名空间选择词法。`PartStore` 按解析器和规范化路径缓存成功结果，解析失败时不登记模型或诊断，后续调用可重试。每个 Part 的 `xmlDocument()` 从解析时留存的私有字节快照建树，首次成功后复用。

## 3. Part Model 关键规则

### 3.1 主文档与背景

- 根须为 Transitional 或 Strict 的 `w:document`。按根的命名空间 URI 和本地名匹配元素与属性。无前缀属性不继承默认命名空间。`w:conformance` 仅接受 `strict`、`transitional`，省略保留 `undefined`，声明不改变宿主命名空间。
- 按 `CT_Document` 顺序读取可选 `w:background`、可选 `w:body`，各至多一次。拒绝未知宿主子元素，跳过非宿主子树。
- 省略背景为 `undefined`，显式空背景保留对象。`color` 保留 `auto` 或六位 RGB，`themeColor` 按 `ST_ThemeColor` 校验，`themeTint` 与 `themeShade` 保留两位十六进制。按[第 2 级](../architecture.md#part-model-校验宽严分级)采用两套 XSD 的独立可选声明，允许缺少主题色时单独出现色调属性，不记诊断。[正文与 XSD 存在差异](../../research/docx/document.md#主文档与正文)，该组合在 Word 中的打开行为`未实测`（首轮主文档调研聚焦包入口与正文边界，未单独构造背景色调组合）。保留各项声明，不解析主题或合成颜色。允许一个 `w:drawing`，跳过绘图和 VML 载荷。

### 3.2 正文边界

`DocumentPart.body` 缺失时为 `undefined`，显式空正文为 `{ blocks: [], sectPr: undefined }`。`CT_Body` 先接受零到多个 `EG_BlockLevelElts`，包括交错的段落、表格、块级包装、范围标记、修订、数学对象和 `altChunk`，再接受至多一个末节 `w:sectPr`。拒绝直属 `w:r`、重复末节及末节后的块。段落内部的节属性不占用末节位置。

`DocumentBody.blocks` 与 `TableCell.blocks` 共用 `BodyBlock`，按文档顺序收录 `{ type: 'paragraph', paragraph }`、`{ type: 'table', table }`、批注范围标记（§3.12）、修订与移动范围标记（§3.14）、块级内容控件（§3.15）。共享读取器 `readBlockContainer` 只读取直属块，不提升包装内的后代。仅正文允许末尾的 `sectPr`，仅单元格允许开头的 `tcPr`，页眉页脚、批注、脚注与尾注容器两者均不接受。省略末节与显式空末节在 [Word 重存时页面参数不同](../../research/docx/document.md#边界输入读取与重存)，不推导页面设置。乱序重存实验未监测修复提示，缺少第 3 级放行依据，仍按 XSD 校验。

### 3.3 共享段落、文本片段与属性

`parts/shared/` 的读取器接受定位到容器的 `XmlReader` 和宿主上下文 `{ ns, relNs, isStrict, errorCode, partPath, ctx }`。宿主按根命名空间选择关系属性命名空间和词法，传入本 Part 的错误码、路径和诊断上下文。递归时按路径携带控件、行内容器和修订的深度与删除语境。读取器不依赖主文档，供单元格、页眉页脚、样式和编号等宿主复用。

- `Paragraph.pPr` 和 `Run.rPr` 各至多一次，须在内容前。跳过的宿主内容也占据顺序位置。保留空段落、空片段、空属性容器与省略的区别。
- `Paragraph.content` 保留 `run`（通过 `.run` 访问）、书签与批注范围起止、修订与移动范围标记、行内内容控件、超链接与简单域。后两者递归保留 `content`，合计最多嵌套 32 层，超过时抛宿主错误。仅 Transitional 简单域可在结果前带一个 `fldData`。不检查书签配对、关系目标或域结果。
- `Run.content` 逐项保留文本、制表、换行、两种连字符、符号、复杂域字符、指令文本、删除文字与删除域指令、脚注与尾注引用和标记、批注引用、批注信息块标记、绘图和对象位兼容分支。`preserveSpace` 只反映节点自身的 `xml:space`，`preserve` 为真，`default` 为假，省略为 `undefined`。不裁剪、拼接、继承空白设置或把 `cr` 改为 `br`。未建模的包装和 VML 等子树不进入内容列表。
- `ParagraphProperties` 按声明顺序读取段落样式、分页开关、编号、行号开关、边框、底纹、制表位、间距、缩进、对齐、大纲级别和段落标记的 `rPr`。`sectPr` 与正文末节使用同一读取器，位于可选 `rPr` 之后、可选 `pPrChange` 之前。保留 `hanging` 与 `firstLine` 各自声明，不计算优先级。Strict 不接受物理方向的缩进属性和对齐枚举。
- `RunProperties` 与段落标记的 `ParagraphRunProperties` 共享基础字符属性，读取样式、字体、开关、颜色、字距、字号、突出显示、下划线、底纹和垂直对齐。根据[属性声明与规范差异](../../research/docx/paragraph-and-run.md#段落与文本片段属性)，基础属性不要求固定顺序。重复的已建模属性会造成单值歧义，按正文拒绝。按[第 2 级](../architecture.md#part-model-校验宽严分级)保留 XSD 允许的大纲级别整数；文本颜色、下划线颜色与底纹属性按各自 XSD 定义独立保留可选字段，不推导默认值。重复属性、极值及独立主题色调组合的 Word 修复行为`未实测`（首轮调研聚焦常规文本与样式重存，未构造此类边界输入）。

### 3.4 通用词法

- `CT_OnOff` 元素省略时调用方保留 `undefined`。仅在元素存在时读取 `w:val`，省略属性为真，空串非法。Strict 允许 `1`、`0`、`true`、`false`，Transitional 另允许 `on`、`off`。
- `ST_DecimalNumber` 无 32 位限制，`ST_UnsignedDecimalNumber` 校验至 `18446744073709551615`。除保留字符串的批注、脚注、尾注、修订、移动范围标识和控件的 `id`、`label` 外，安全整数返回 `number`，更大绝对值保留十进制字符串，避免精度损失。
- 无后缀的 twip、半磅、八分之一磅均保留整数和各自单位。两种 twip 与半磅另接受 `mm`、`cm`、`in`、`pt`、`pc`、`pi` 后缀并保留字符串，仅有符号 twip 接受负长度。按第 2 级接受[零和规范示例中的负有符号长度](../../research/docx/paragraph-and-run.md#数值单位与词法)（Word 对零值与负长度极值的表现`未实测`，首轮实测仅覆盖常规字号与单位重存），不换算或舍入。词法函数只供包内解析器使用。

### 3.5 表格与单元格

- 按[表格结构与顺序](../../research/docx/table.md#结构顺序与基数)检查 `tblPr → tblGrid → tr*`、`tblPrEx → trPr → tc*` 和 `tcPr → 块级内容`。处理表前范围标记，保留行级与单元格级控件（§3.15），跳过直属的 `w:customXml` 和修订子树。行和单元格数组只含直属声明。表格沿单元格路径最多 32 层（外表为第 1 层），与行内嵌套分别计数，超限抛宿主错误。
- 两套 XSD 都要求 `tblPr` 与 `tblGrid` 各出现一次。`tblPr` 缺失按 XSD 拒绝（Word 行为`未实测`，尚无放行依据）。缺网格按[第 2 级](../architecture.md#part-model-校验宽严分级)放行并保留 `tblGrid: undefined`，不记诊断，依据是[正文规定与 Word 重存](../../research/docx/table.md#网格与合并)；不构造网格，显式空网格为 `{ columns: [] }`。
- 按[表格属性词法](../../research/docx/table.md#表格属性与词法)读取样式、宽度、对齐、缩进、边框、底纹、布局、边距与条件格式开关。保留逻辑方向和 Transitional 物理方向，不换算百分比、长度或位掩码。表宽、单元格宽度、缩进和边距按 `ST_MeasurementOrPercent` 的联合类型校验，仅 Transitional 接受裸整数。Strict 的类型定义与 XSD 一致，正文中的 `dxa` 裸整数示例未纳入词法，Word 对该输入的行为未实测，现有 Strict 样本仅观察到带单位的单元格宽度与边距。网格列宽与行高使用非负 twip 词法。行高、表头与禁止跨页开关无固定顺序，重复已建模行属性会造成单值歧义，予以拒绝。重复行属性的 Word 行为未实测，已有实验聚焦网格和合并。
- `gridSpan` 按整数保留，不按网格截断。`vMerge` 分别保留省略、`{ val: undefined }`、`{ val: 'restart' }` 和 `{ val: 'continue' }`，不推导合并区域。按 [§17.4.65 与 MS-OI29500 的差异](../../research/docx/table.md#嵌套表格与末尾段落)拒绝没有块级内容的单元格，允许仅有内表或末块为表格。已跳过的块和 `mc:AlternateContent` 也可使 `blocks` 为空，无需为此补段落。无尾段样本超时，不能据此判定 Word 拒收。

### 3.6 共享节属性

- `DocumentBody.sectPr` 和 `ParagraphProperties.sectPr` 分别保留末节与段落内的节属性。省略为 `undefined`，空节保留空引用数组。按 [CT_SectPr 顺序](../../research/docx/sections-headers-footers.md#节属性的位置与顺序)检查已知子元素，脚注和尾注属性见 §3.13，节属性变更见 §3.14，未建模的页边框等只占顺序位置。
- 页眉、页脚引用可交错，合计至多六条。`headerReferences` 和 `footerReferences` 各按出现顺序保留 `type` 与宿主关系命名空间的 `rId`。按[第 2 级](../architecture.md#part-model-校验宽严分级)采用 [XSD 的基数](../../research/docx/sections-headers-footers.md#页眉页脚与页别)，保留重复引用，不记诊断。重复同类引用未实测，既有 Word 实验只覆盖不同页别。关系有效性、跨节继承和页别选择留给语义层。
- `type.val` 区分空元素和显式分节方式。`pgSz` 各字段可省略，`pgMar` 七项必填，只有上下边距可负。`pgNumType` 保留编号格式与章节声明，`cols` 独立保留父级开关、栏数与至多 45 个直属栏。`titlePg` 沿用开关规则，`docGrid` 保留行距和字距的原始整数，不推导分页或版式。

### 3.7 样式定义

- 按 [CT_Styles](../../research/docx/styles-and-numbering.md#样式定义) 顺序读取可选的 `docDefaults`、可选的 `latentStyles` 和任意多个 `style`。`docDefaults.rPrDefault.rPr` 与 `docDefaults.pPrDefault.pPr` 的每层容器独立保留省略态。`latentStyles.lsdExceptions` 按顺序保留必填名称与可选行为，既不应用默认值，也不按 `count` 截断或补齐。
- `StylesPart.styles` 按原顺序保留四类样式。`type`、`styleId`、`default`、`customStyle` 均可省略。保留重复标识和同类型的多个默认样式，不分配标识、不选择默认项，保留 `basedOn`、`next` 和 `link` 的引用标识，不解引用。未建模的 `autoRedefine`、`hidden`、个人样式标志与 `rsid` 仅占顺序位置。
- 样式和每个 `tblStylePr` 按相同顺序复用五种属性读取器。条件区域 `type` 必填，重复区域不合并。样式中的 `tblPr` 使用 `CT_TblPrBase`，不接受 `tblPrChange`。默认属性、样式、条件区域和编号级别中的 `pPr` 使用 `CT_PPrGeneral`，不接受段落标记 `rPr` 或 `sectPr`。

### 3.8 编号定义

- 按 [CT_Numbering](../../research/docx/styles-and-numbering.md#编号定义实例与段落引用) 顺序读取 `numPicBullets`、`abstractNums`、`instances` 和可选的 `numIdMacAtCleanup`。图片项目符号保留必填整数标识，检查一个 `drawing` 或仅 Transitional 可用的 `pict`，跳过载荷。仅有 `mc:AlternateContent` 时保留 XML，不选择分支。
- 抽象定义的 `levels` 与实例的 `levelOverrides` 各至多九项。按文档顺序读取，不限制整数标识的取值为 0 到 8，不依据 `singleLevel` 截断，也不合并父子 `ilvl`。实例必须先声明一次 `abstractNumId`，悬空引用原样保留，不记诊断。
- 定义和覆盖共用 `NumberingLevel`。`nsid`、`tmpl`、`tplc` 保留八位十六进制字面量。`numFmt` 和 `format` 分别保留 `w:numFmt` 的必填 `val` 和可选 `format`。`lvlText` 区分省略、空容器和空字符串，`isNull` 保留 `w:null`。仅 Transitional 可在 `lvlPicBulletId` 与 `lvlJc` 之间跳过 `legacy`。不推导起值、编号文本或重启规则。

**Transitional 缺少实例标识按[第 3 级](../architecture.md#part-model-校验宽严分级)放行。** 两套 XSD 均要求 `w:num/@w:numId`。[Word for Mac 16.118.1 的 Transitional 合成输入实验](../../research/docx/styles-and-numbering.md#边界输入读取与重存)中，仅删除该属性时未捕获修复提示，重存后段落改为引用新增九级定义对应的实例。该结果不能推导原标识。Transitional 保留 `numId: undefined`，每次缺失在 `NumberingPart.diagnostics` 记录一条 `MISSING_REQUIRED_ATTRIBUTE`，含 Part 路径、`element: 'num'` 与 `attribute: 'numId'`，不写 `rawValue`。Strict 的 Word 行为`未实测`，按 XSD 仍拒绝缺失 `numId`。显式空串、非法整数、缺失其他必填标识或实例缺少抽象定义引用均抛出 `INVALID_NUMBERING`。

### 3.9 文档设置

- 按 [CT_Settings](../../research/docx/sections-headers-footers.md#文档设置) 的相对顺序读取 `zoom`、`trackRevisions`、`documentProtection`、`defaultTabStop`、`evenAndOddHeaders`、`footnotePr`、`endnotePr` 和 `compat`，各至多一次。未建模子树整体跳过。制表位沿用非负 twip 词法，两个开关沿用 §3.4 的省略规则。
- `zoom.val` 与 `zoom.percent` 分别保留。百分比保留带百分号的字面量，Transitional 另接受裸整数，按整个百分点读取。两套 XSD 要求 `percent`，正文讨论了省略行为，按[第 2 级](../architecture.md#part-model-校验宽严分级)保留 `undefined`，不记诊断。[Word for Mac 重存](../../research/docx/sections-headers-footers.md#边界输入读取与重存)将缺失值与 `82.5%` 都改写成 `100`，不据此补值或舍入。既有实验仅覆盖 Transitional，Strict 重存未实测。
- `documentProtection` 保留编辑限制、开关与两组独立的保护声明。Strict 拒绝 Transitional 专属属性。只检查词法，不计算散列、验证密码或推导保护状态。`compat.compatSettings` 只读取直属兼容项，保留重复、空串和可选属性的省略态，不解释应用语义。

### 3.10 页眉、页脚与主题

- [页眉与页脚](../../research/docx/sections-headers-footers.md#页眉页脚与页别)分别校验 `w:hdr` 和 `w:ftr`，复用 `readBlockContainer` 读取直属块。空根保留 `blocks: []`，拒绝直属 `w:sectPr` 和 `w:tcPr`。不按开关过滤引用，不选择当前页内容或推导跨节继承。
- [主题](../../research/drawingml/theme.md)直接返回共享层的 `ThemePart`，不合并文档样式或换算主题色。所有入口均通过同一 `PartStore` 登记成功加载的模型与诊断。

### 3.11 文本片段中的绘图与兼容分支

- `Run.content` 的 `drawing` 项通过 `.drawing.items` 保留 `wp:inline`、`wp:anchor` 和兼容分支的声明顺序。主文档、页眉和页脚复用同一读取器。背景与编号图片载荷仍由 XML Tree 提供。
- 按[行内与浮动对象的顺序](../../research/docx/drawing-inline-anchor.md#行内与浮动对象的顺序)校验已建模子元素。间距、尺寸和偏移保留 EMU，效果范围和点坐标另可保留带单位的字符串。锚点 `simplePos` 表示可选布尔属性，`simplePosPoint` 表示必需的同名坐标子元素。水平和垂直定位各自保留 `relativeFrom` 和互斥的 `align` 或 `posOffset`。五种环绕以 `wrap.type` 区分，间距与效果范围独立于外框。紧密与穿越环绕保留多边形的起点、至少两个后续点及可选编辑标记。跳过 `wp14` 等扩展，不推导位置或环绕结果。
- [Word for Mac 16.118.1 的合成输入实验](../../research/docx/drawing-inline-anchor.md#边界输入读取与重存)中，省略锚点的 `simplePos` 属性、空绘图和同一绘图含多个对象均触发了打开错误，而两套 XSD 允许这三种写法。当前实现暂按 XSD 放行并分别返回 `undefined`、空数组和有序多项（不补值、不记诊断），此项为待维护者后续裁决是否收紧至[第 4 级](../architecture.md#part-model-校验宽严分级)的已知宽松边界。Strict 的 Word 重存行为`未实测`。
- `WordGraphic` 保留 `graphicData/@uri`，按直属载荷的命名空间读取 `picture`、`chartRId`、`chartExRId`、`shape` 和 `group`。XSD 的通配符允许多项，不同种类的载荷可共存。每个字段至多保留一项，同类载荷重复时抛宿主错误。图片保留非视觉属性、图片填充与形状属性。标准图片与图表的元素和关系属性随宿主根变体切换，扩展图表的 `r:id` 固定使用 2006 关系命名空间。其他载荷经 `xmlDocument()` 查看。ChartEx 只依照[扩展声明](../../research/docx/drawing-inline-anchor.md#图形数据与关系)读取，现有合成输入的打开错误不能推断原生 Word 支持范围。
- `w:r` 的 `alternateContent` 项通过 `.alternateContent` 访问分支，每个分支含 `content`。绘图内的同类项直接含 `choices` 和 `fallback`，每个分支含 `items`。按[对象位 MCE 约定](../architecture.md#mcemcalternatecontent建模约定)读取至少一个选择项和至多一个末尾回退，保存 `requires` 原文和按分支作用域解析的 `requiresNamespaces`。前缀必须已绑定。缺少回退为 `undefined`，显式空回退保留空列表。两处在同一路径上合计最多 32 层，独立于表格及超链接、简单域的深度限制。

#### 形状、文本框与组合

依据[形状、文本框与组合的规范和 Word for Mac 16.118.1 实测](../../research/docx/shapes-and-textboxes.md)，按元素的命名空间和本地名识别载荷，不要求 `graphicData/@uri` 与该命名空间相同。兼容分支中的 `Requires="wps"` 和 `Requires="wpg"` 仍按原文及局部绑定保留。`FParagraph.text()` 跳过绘图，分支选择沿用 [Facade 支持清单](./facade.md)。

- `WordprocessingShape` 读取 `wps:wsp`。可选 `cNvPr` 之后必须有 `cNvSpPr` 或 `cNvCnPr` 之一，保留 `txBox`、锁定或连接端点。随后依次读取必填 `spPr`、可选 `style`、可选 `extLst`、至多一个 `txbx` 或 `linkedTxbx`，最后必须有 `bodyPr`。无文字形状也要求 `bodyPr`，允许空元素（实验 02、06）。`normalEastAsianFlow` 与 `bodyPr.vert` 分别保留。非视觉属性、形状属性、样式、文字属性与扩展列表复用 DrawingML 读取器。形状、首框、后续框、组合和图形框各自的 `extLst` 省略为 `undefined`，显式空列表为 `[]`，未知扩展保留独立节点。
- `WordTextbox.blocks` 经 `readBlockContainer` 按原序读取段落、表格、修订、批注范围标记与移动范围标记、内容控件，不接受直属 `sectPr`、`tcPr`、`r` 或 `drawing`。不按重存结果补段落（实验 01、05）。`txbxContent` 按序记录容器的命名空间和各自的块数，区分容器省略、显式为空和 `w`、`wne` 两个容器依次出现。首框 `id` 省略不补零，`WordLinkedTextbox` 必填 `id` 和 `seq`，不重编号、不校验跨框唯一性或分配文字。
- `WordprocessingGroup` 读取 `wpg:wgp` 与 `wpg:grpSp`，要求 `cNvGrpSpPr` 和 `grpSpPr`，保留组坐标与子坐标系。`items` 按序保留形状、内层组合、图片和 `WordGraphicFrame`，允许空组。图形框按序要求 `cNvPr`、`cNvFrPr`、`xfrm` 与独立的 `a:graphic`。`contentPart` 通过 XML Tree 查看。组合与 `w:drawing` 沿每条路径各限 32 层，最外层各计为第 1 层，进入图形框或文本框不重置计数。
- **第 2 级**。形状和组合按 XSD 保留可选的 `cNvPr`，不按父节点收紧。文本框标识与序号按无符号 16 位整数读取，允许 `seq="0"`。正文限制嵌套文本框，块读取器按 XSD 允许段落中的绘图递归。位置违规、序号零值和嵌套文本框的 Word 行为未实测，实验 07 只验证了框内无文字形状能打开，未取得重存件。
- **Strict 与 Transitional**。两套宿主均识别微软扩展和对应 `wp` 下的形状与组合。标准 `wp` 元素使用宿主对应的 DrawingML Main。微软 `wps` 和 `wpg` 扩展在 Strict 宿主中同时接受 Strict 和 MS-ODRAWXML §5.2、§5.4 导入的 2006 DrawingML Main。按子元素实际命名空间读取对应子树，两套命名空间共用顺序与基数校验。
- **文本框内容容器**。标准 `wp:txbx` 要求一个 `wp:txbxContent`。[实验 04](../../research/docx/shapes-and-textboxes.md#strict-的载荷与内容容器)中，Word for Mac 16.118.1 重存时写出 Strict `wp:wsp/wp:txbx/wne:txbxContent`。该写法按原样保留，不记诊断。重存件尚待重新打开验证，未确认满足第 1 级的无修复弹窗条件。微软 `wps:txbx` 支持 `wne:txbxContent`。输入使用 Strict `w:txbxContent` 时按第 3 级读取并记录 `UNEXPECTED_ELEMENT`，两种输入仅在同一份文档中实测过。

### 3.12 批注与现代线程批注

依据[规范与 Word for Mac 16.118.1 实测](../../research/docx/comments.md)，五份 Part 独立按需读取。扩展 Part 按各自固定命名空间匹配根和属性，开关沿用 2006 词法，允许 `on/off`。列表保留原序、重复项与空列表。读取任何一份均不加载其余四份。

- `CommentsPart.comments` 读取 `w:comments/w:comment`。批注、范围标记和引用的 `w:id` 必填，按 `ST_DecimalNumber` 校验，保留字符串中的符号和前导零。按[第 2 级](../architecture.md#part-model-校验宽严分级)接受缺少 `w:author`，与空串区分，不记诊断（实验 07）。保留 `initials` 和 `date` 的省略态。重复编号不合并，空批注保留 `blocks: []`（08、09）。`Comment.blocks` 复用共享块读取器，按序保留段落、表格和范围标记。
- 正文、单元格、页眉页脚与批注的 `BodyBlock`，以及段落、超链接与简单域的 `ParagraphContent`，按原层级收录 `commentRangeStart` 和 `commentRangeEnd`。可选 `displacedByCustomXml` 仅接受 `next` 或 `prev`。`RunContent` 收录带编号的 `commentReference` 和无编号的 `annotationRef`。保留单边范围及页眉页脚中的标记（04、05、10），不配对或移动锚点。门面块视图跳过标记，文本投影不为标记增加字符。
- `Paragraph.paraId`、`textId` 只取 `w14` 属性。它们与扩展中的段落和持久标识均按 `ST_LongHexNumber` 校验八位十六进制，保留前导零与大小写。缺少批注编号、非法段落标识立即抛宿主错误（13、14）。
- [MS-DOCX §2.6.2.3–§2.6.2.4](../../research/docx/comments.md#现代批注扩展) 正文要求声明 `w14:textId` 时同时声明 `w14:paraId`，XSD 独立声明两个属性，未约束两者同时出现。按[第 2 级](../architecture.md#part-model-校验宽严分级)采用较宽的 XSD 约束，允许单独声明 `w14:textId`，保留 `paraId` 为 `undefined`，不记诊断，也不额外收窄标识数值范围。已有 Word 实验聚焦标识关联和非法词法，单独声明 `w14:textId` 与数值边界均未实测。
- `CommentsExtendedPart.entries` 读取 `w15:commentsEx/w15:commentEx` 的必填 `paraId`、可选 `paraIdParent` 和 `done`。前两者分别指向本批注和父批注的末段。区分省略、显式假与显式真，不从父项推导状态（03、11）。
- `CommentsIdsPart.entries` 读取 `w16cid:commentsIds/w16cid:commentId` 的必填 `paraId` 和 `durableId`。`CommentsExtensiblePart.entries` 读取 `w16cex:commentsExtensible/w16cex:commentExtensible` 的必填 `durableId`、可选 `dateUtc` 和 `intelligentPlaceholder`。日期均校验 `xsd:dateTime`，保留原时区写法，不在 `date` 和 `dateUtc` 间换算。
- `CommentsExtensiblePart.extLst` 和 `CommentExtensible.extLst` 分别保留根末尾和单条内的 `w16cex:extLst`，各至多一个。省略为 `undefined`，显式空列表为 `[]`。每个直属 `w16:ext` 按声明顺序保留为 `UnknownExtension`（`type: 'unknown'`、可选的 `w16:uri` 和 `node`）。`XmlReader.readNode()` 截取整个 `w16:ext` 为独立的 `XmlNode`，保留命名空间上下文和载荷，无需构建整份 Part 的 XML Tree。
- `PeoplePart.people` 读取 `w15:people/w15:person`，必填 `author`，至多一个 `presenceInfo`，出现时必填 `providerId` 与 `userId`。不限制提供方枚举。各 Part 均不检查作者匹配、引用目标、回复链或回复上的占位开关（11、12）。

### 3.13 脚注与尾注

依据[两套 XSD 与 Word for Mac 16.118.1 实测](../../research/docx/footnotes-and-endnotes.md)，主文档的两份注释 Part 各自独立加载。读取正文引用、节属性或文档设置均不触发注项加载。

- `FootnotesPart.footnotes` 和 `EndnotesPart.endnotes` 分别按根下直属 `w:footnote`、`w:endnote` 的声明顺序返回 `readonly Note[]`，空根返回空数组。尽管 ECMA-376 正文提及省略 `w:id` 的情形且实验 09 同时残留悬空引用、无法单因子隔离 Word 报错原因，但两套 XSD 均将 `w:id` 定义为必填主键，缺失后注项无法被正文或设置引用定位，因此按 XSD 要求必填，与引用一样按 `ST_DecimalNumber` 校验并保留符号和前导零。按[第 2 级](../architecture.md#part-model-校验宽严分级)保留重复编号，不合并、不记诊断（08）。`type` 可为 `normal`、`separator`、`continuationSeparator` 或 `continuationNotice`，省略时保留 `undefined`，不由 ID 推断类型或模拟 Word 重编号（05）。非法枚举按 XSD 拒绝，实验 12 未获得独立重存结果。
- `Note.blocks` 复用 `readBlockContainer`，保留直属段落、表格、批注范围标记、修订和移动范围标记。空注项保留 `blocks: []`，不补空段落、编号标记或特殊注项（02、03、07）。拒绝直属 `w:r`、`w:sectPr` 和 `w:tcPr`。
- `RunContent` 的 `footnoteReference` 和 `endnoteReference` 保留必填 `id` 与可选 `customMarkFollows`，开关按宿主变体校验，省略时不补值。后继标记文字仍是独立文本。`footnoteRef`、`endnoteRef`、`separator` 和 `continuationSeparator` 均为空标记。续页提示只作为注项类型。六种标记均不增加段落文本，不解析引用或检查目标类型（06、10、11）。
- `SectionProperties` 在页眉页脚引用后、`type` 前依次读取 `footnotePr` 和 `endnotePr`。`SettingsPart` 在 `evenAndOddHeaders` 之后、`compat` 之前依次读取这两项（未建模的 `updateFields`、`hdrShapeDefaults` 按 §3.9 整体跳过）。两处各项均至多一次，省略与空对象分开保留。容器内依次为可选的 `pos`、`numFmt`、`numStart`、`numRestart`，各至多一次且出现时必填 `w:val`。脚注位置允许 `pageBottom`、`beneathText`、`sectEnd`、`docEnd`，尾注只允许后两者。编号格式沿用 §3.8 的 `numFmt` 与 `format`。起值按有符号整数读取，重启方式为 `continuous`、`eachSect` 或 `eachPage`。保留两层各自的声明，不推导覆盖、分页位置或显示编号（03、05）。
- 仅文档设置允许在上述序列后追加零到三条同类特殊项引用。`DocumentFootnoteProperties.footnotes` 和 `DocumentEndnoteProperties.endnotes` 按序保留必填的 `w:id` 字符串，零条时省略字段。拒绝第四条、异类引用及节级引用。引用与属性错误使用所在 Part 的错误码。

### 3.14 修订记录

依据[两套 XSD 与 Word for Mac 16.118.1 实测](../../research/docx/tracked-changes.md)，按 XML 位置区分修订容器、空标记与属性变更。解析不依赖设置中的 `trackRevisions`，不模拟 Word 的重编号、扁平化或快照改写。

- `BodyBlock`（正文、单元格、页眉、页脚、批注、脚注与尾注）和 `ParagraphContent`（段落、超链接与简单域）按序保留 `RunTrackChange` 和 `MoveRangeMarker`。`ins`、`del`、`moveFrom`、`moveTo` 的 `content` 可为空，保留直属片段、书签、批注与移动范围标记、行内控件和嵌套修订。块级位置沿用同一内容组，拒绝直属 `w:p`、`w:tbl`、`w:t` 元素、超链接、简单域和 `subDoc`（容器内游离字符数据沿用全仓 `XmlReader.readChildren()` 跳过约定）。四种修订沿同一路径合计最多 32 层，与超链接和简单域分别计数（实验 04、07）。`embeddedPictures()`、`charts()` 与 `chartExs()` 暂不递归进入修订容器，修订内绘图可通过 Part Model 检查。
- 修订及移动范围的 `id` 按 `ST_DecimalNumber` 校验并保留符号和前导零。允许重号（08），不匹配锚点或检查移动覆盖关系。两侧范围起点必填 `name`，`colFirst` 与 `colLast` 独立可选。起止的 `displacedByCustomXml` 仅接受 `next`、`prev`。终点只允许编号和该位置属性。
- **第 2 级**。按 §17.13.5 允许省略 `author`，区分缺失与空串，不记诊断（05）。移动起点的 `date` 也可省略。日期按 `xsd:dateTime` 校验，保留原时区。缺作者仅实测 Transitional 插入，移动起点缺属性与错位域指令未实测，沿用正文与 XSD 中较宽的约束。
- **第 3 级**。仅 Transitional 的 `CT_RunTrackChange` 插入容器允许缺少 `w:id`（06），保留 `id: undefined`。每次缺失向所属 Part 记录 `MISSING_REQUIRED_ATTRIBUTE`，带路径、`element: 'ins'` 和 `attribute: 'id'`，不写 `rawValue`。Strict 缺号未实测，按 XSD 拒绝。其余**已建模**修订（包括段落标记和行的空插入标记）、范围标记与属性变更均要求编号。显式空串和非法整数一律拒绝。未建模的 `w:numPr/w:ins`、`w:tbl`/`w:tr` 直属修订及 `w:tblPrEx`/`w:tblPrExChange` 当前跳过，可通过 `xmlDocument()` 检查。
- **第 4 级**。`RunContent` 的 `delText`、`delInstrText` 与普通文字和域指令共用 `CT_Text` 读取器，保留 `text` 和本节点的 `preserveSpace`。XSD 不区分祖先，实验 09、10 均触发修复，故在 `w:del` 内遇到 `w:t` 或在其外遇到 `w:delText` 时抛宿主错误。删除区上下文沿嵌套修订和片段内兼容分支传递。实测仅覆盖 Transitional 普通片段，Strict 和嵌套位置沿用同一规则。域指令按 XSD 保留，不检查其所在删除区或复杂域边界。
- `ParagraphRunProperties` 在基础属性前依次允许 `ins`、`del`、`moveFrom`、`moveTo`，`TableRowProperties` 在基础属性后依次允许 `ins`、`del`，各至多一次，均为空的 `TrackChange`。`TableCellProperties.cellChange` 在基础属性后至多选一个 `cellIns`、`cellDel`、`cellMerge`。仅合并修订读取可选的 `vMerge` 和 `vMergeOrig`（`cont`、`rest`），不补默认值。

下列变更在各自容器末尾至多出现一次。原声明按宿主变体读取，禁止嵌套变更。除节属性外均须有且仅有一个对应的原属性或网格，允许显式空快照。当前值与旧值分开保留（02）。

| 访问路径 | 原声明的边界 |
| --- | --- |
| `pPr.pPrChange.pPr` | 仅基础段落属性，无 `rPr` 或 `sectPr` |
| `pPr.rPr.rPrChange.rPr` | 允许基础字符属性前的段落标记修订 |
| `r.rPr.rPrChange.rPr` | 仅基础字符属性 |
| `tblPr.tblPrChange.tblPr` | 仅基础表格属性 |
| `trPr.trPrChange.trPr` | 仅基础行属性，无行插入或删除 |
| `tcPr.tcPrChange.tcPr` | 允许 `cellChange` |
| `sectPr.sectPrChange.sectPr` | 可省略，保留 `undefined`，不允许页眉页脚引用 |
| `tblGrid.tblGridChange.tblGrid` | 旧网格保留 `columns`。变更本身只有 `id`，拒绝 `w:author` 和 `w:date` |

### 3.15 内容控件

- 依据[四种位置的内容控件](../../research/docx/sdt-and-metadata.md#四种位置的内容控件)，正文、单元格、页眉页脚、批注、脚注和尾注的 `BodyBlock` 收录 `SdtBlock`，段落、超链接、简单域和修订中的行内内容收录 `SdtRun`。两者均以 `type: 'sdt'` 区分，`sdtContent` 分别为块或行内内容数组。保留修订的删除语境。
- `Table.rows` 和 `TableRow.cells` 仍只含直属行和格。有控件时，`sdtRows` 和 `sdtCells` 分别保留 `SdtRow` 和 `SdtCell`。每个控件的 `index` 是与同层直属行或格合并后的零基序号，按数组顺序插入即可还原原序。内容容器沿用相同的数组与序号规则，允许多行、多格及同层控件。四种位置沿同一路径合计最多 32 层，与表格、超链接和简单域、修订的深度独立。
- 按序读取可选的 `sdtPr`、`sdtEndPr`、`sdtContent`，各至多一次。省略内容为 `undefined`，显式空内容保留空数组或空行、格容器。块级 `sdtContent` 按 `EG_ContentBlockContent` 拒绝直属 `w:altChunk`，其他块级宿主仍跳过该元素。保留原始缓存内容，不按 Word 重存行为移动后续段落（04–06）。`sdtEndPr.rPr` 保留全部结束字符属性，与 `sdtPr.rPr` 独立。
- `sdtPr` 保留名称、标记、十进制标识、锁定、占位部件、开关、映射、标签和导航顺序。`control.type` 区分十二种标准分支与 `w14:checkbox`，不补富文本默认值。日期的存储方式和日历保留空元素与缺值。列表按原序保留可选显示文字和值。复选框仅读取 `w14` 命名空间内的选中声明、字体及四位符号。
- **第 2 级**。两套 XSD 要求 `w:storeItemID`，但 §17.5.2.6 明确允许省略。缺少该属性时，仅实测了 Transitional 文档，Word 重存时补写了标识（08）。Strict 未实测。两种变体均保留 `undefined`，不记诊断。缺 `w:xpath` 则抛宿主错误（07），不求值 XPath 或替换缓存内容。
- **第 3 级**。Transitional 非法锁值在 Word 重存时被移除（09）。保留 `lock: undefined`，向所属 Part 记录 `INVALID_VALUE`、`element: 'lock'`、`attribute: 'val'` 与原文。Strict 此项未实测，按 XSD 拒绝。空 `w:lock` 在两套 XSD 中均合法，不记诊断。

### 3.16 自定义 XML、文档属性与字体表

- 关系类型按主文档变体匹配。字体表、两种包根属性和每项的数据项属性各至多一条内部关系，缺失时为 `undefined`。数据项仅流式检查 XML，按需提供 XML Tree。通用 XML 不产生诊断，`customXml()` 按路径单独缓存成功加载的数据项，避免覆盖 `PartStore` 中同路径业务 Part 的诊断。数据项属性仍由 `PartStore` 缓存。列表全部成功后缓存，重试复用已成功的项。`ds:datastoreItem` 采用 XSD 与 Word 一致的 `customXml` 命名空间，`itemId` 取必填的 `ds:itemID`。省略 `schemaRefs` 与空数组分开保留，不加载外部 Schema。文档内的 `w:customXml` 标记仍跳过。
- `AppPropertiesPart` 沿用元素大小写，按 `xsd:all` 拒绝重复项。保留统计数、应用版本和安全声明，不推算布局。`CustomPropertiesPart.properties` 保留声明顺序、必填 GUID、带符号的 32 位 `pid`、可选名称和链接目标，不合并重号。每项恰有一个直接变体值，不能直接使用 `vt:variant`。向量和数组保留基型、大小或边界及各项，不按声明大小分配空间。按第 2 级采用 XSD 允许的向量声明，不按正文收紧基型与项数的关联约束。向量 `size` 与实际项数不符的样例仅做了[两套 XSD 校验](../../research/docx/sdt-and-metadata.md#xsd-对照)，Word 行为未实测。容器沿每条路径最多嵌套 32 层。64 位整数和十进制小数用字符串表示。`r4` 和 `r8` 按 [XML Schema 的空白规则](../../research/docx/sdt-and-metadata.md#扩展属性与自定义文档属性)去除首尾 XML 空白，有限值用数字表示，特殊值保留 `INF`、`-INF`、`NaN` 字面量。
- `FontTablePart.fonts` 按序保留字体。缺少 `w:name` 时拒绝（10）。保留备用名、十字节 PANOSE、字符集、族、TrueType 标记、间距、六项签名位图和四种嵌入声明。两种变体均允许 `w:characterSet`，仅 Transitional 允许同时保留一字节的 `w:val`。嵌入声明必带 `r:id`，不加载字体或推导替代字体。

## 4. 已确认的 Facade 契约

`openDocument(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument` 与 `FDocument.open` 等价，打开选项沿用 `OpenPackageOptions`。

| 成员 | 契约 |
| --- | --- |
| `parts` | `DocumentParts`，提供 §2 所列的主文档及各按需入口 |
| `rawPackage` / `rawPart` | 当前 OPC 包与主文档 Part，后者与 `parts.document.rawPart` 相同 |
| `diagnostics()` | 只读聚合已加载 Part 的诊断，不触发额外解析 |
| `xmlDocument()` | 与 `parts.document.xmlDocument()` 共享缓存 |

`embeddedPictures()`、`charts()` 和 `chartExs()` 仅从 `DocumentPart.body` 出发，递归遍历表格单元格、段落、超链接、简单域与文本片段，只取行内绘图和浮动锚点的 `a:graphicData` 直接载荷，不进入组合（含图形框）、文本框、内容控件（`w:sdt`）或修订容器。两处兼容分支均按所有 Choice 再 Fallback 的顺序访问。每个列表独立加载，保留重复引用，全部成功后才缓存数组。任一分支的对应引用损坏即抛错，重试时复用已成功加载的 Part。没有正文或没有对应引用时返回空数组。

图片列表只取 `pic:pic` 的 `blipFill.blip.embed`，跳过仅有 `link` 的外链图片。`embeddedImage(source, rId)` 接受本包的 OPC Part 实例，包括页眉页脚的 `rawPart`，校验 Strict 或 Transitional 的内部 `image` 关系与目标。图表的[样式](../../research/drawingml/chart-style.md)和[配色](../../research/drawingml/chart-color-style.md)入口只接受本包已加载的普通或扩展图表实例。两类关系分别合计 2011、2012 两种 URI，各至多一条，缺失返回并缓存 `undefined`。

`blocks()`、`paragraphs()`、`tables()` 与 `sections()` 按需缓存正文视图。`text()` 只连接正文直属段落，按主文档根命名空间选择片段内的兼容分支。`FSection.header()` 与 `footer()` 只解析本节指定页别的首条匹配引用。正文块、表格层级、文本映射、MCE 支持清单与分节错误边界见 [Facade 专项设计](./facade.md)。

## 5. 错误边界（`DocxError` 与下层错误透出）

| 错误码 | 触发条件 |
| --- | --- |
| `MISSING_DOCUMENT` | 包根缺少 `officeDocument` 关系、关系指向外部或目标不存在。悬空内部目标附规范化路径 |
| `INVALID_DOCUMENT` | 主文档根、已建模属性词法或已检查的子元素顺序、基数和位置非法，附 Part 路径 |
| `INVALID_FONT_TABLE` | 字体表关系或字体声明非法 |
| `INVALID_CUSTOM_XML` | 数据项关系、属性关系或数据项属性声明非法 |
| `INVALID_APP_PROPERTIES` | 包根扩展属性关系、扩展属性或其变体值非法 |
| `INVALID_CUSTOM_PROPERTIES` | 包根自定义属性关系、属性声明或其变体值非法 |
| `INVALID_STYLES` | 样式关系重复、外部或悬空，或样式 Part 的根、已检查结构或属性非法 |
| `INVALID_NUMBERING` | 编号关系重复、外部或悬空，或编号 Part 的根、已检查结构或属性非法，缺失实例标识的例外见 §3.8 |
| `INVALID_SETTINGS` | 设置关系重复、外部或悬空，或设置 Part 的根、已检查结构或属性非法 |
| `INVALID_FOOTNOTES` | 脚注关系重复、外部或悬空，或脚注根、注项标识、类型或块内容非法 |
| `INVALID_ENDNOTES` | 尾注关系重复、外部或悬空，或尾注根、注项标识、类型或块内容非法 |
| `INVALID_COMMENTS` | 批注关系重复、外部或悬空，或根、编号、日期或批注块非法 |
| `INVALID_COMMENTS_EXTENDED` | 回复扩展关系重复、外部或悬空，或根、条目、段落标识或完成开关非法 |
| `INVALID_COMMENTS_IDS` | 标识表关系重复、外部或悬空，或根、条目或必填标识非法 |
| `INVALID_COMMENTS_EXTENSIBLE` | 扩展属性关系重复、外部或悬空，或根、结构、持久标识、日期或占位开关非法 |
| `INVALID_PEOPLE` | 人员关系重复、外部或悬空，或根、人员或身份声明非法 |
| `INVALID_HEADER` / `INVALID_FOOTER` | 指定关系缺失、类型不符、外部或悬空，或对应 Part 的根或块内容非法 |
| `INVALID_IMAGE` | 来源不属于本包，或图片关系缺失、类型错误、外部或悬空 |
| `INVALID_CHART`（`DrawingMlError`） | 图表关系缺失、类型错误，图表实例不属于本包缓存，样式或配色关系重复，或上述关系指向外部、目标缺失或出现不可放行的图表/样式结构错误（DrawingML 第 3 级放行的非致命偏差记录在 `doc.diagnostics()`） |
| `INVALID_THEME`（`DrawingMlError`） | 主题关系重复、外部或悬空，或 DrawingML 主题 XML、结构或属性非法 |

OPC 跳过 `Target` 缺失或为空的关系条目，相关诊断见 `doc.rawPackage.diagnostics()`。出向关系缺失、重复、类型不符或指向外部时，关系错误附来源 Part 路径，包根属性关系附 `/_rels/.rels`。悬空时附规范化目标路径，解析失败时附相应 Part 路径。

容器、解压限制和核心属性错误沿用 `OpcError`。WordprocessingML、自定义 XML 和文档属性的 XML 语法和解码错误沿用 `XmlError`。绘图子树内的 `DrawingMlError` 包装为主文档、脚注、尾注、批注、页眉或页脚对应的 `DocxError` 并保留 `cause`。独立主题和图表相关 Part 的解析错误由共享层直接透出，图表 XML 语法错误为 `XmlError`。

## 6. 解析规则实测依据索引

1. [主文档](../../research/docx/document.md)涵盖包入口、命名空间、背景和正文顺序。
2. [段落与文本片段](../../research/docx/paragraph-and-run.md)涵盖属性顺序、开关省略、数值、长度、特殊字符、书签、超链接和域。
3. [表格](../../research/docx/table.md)涵盖网格、合并和单元格内容约束。
4. [节、页眉页脚与设置](../../research/docx/sections-headers-footers.md)涵盖节属性位置、关系与开关。
5. [样式与编号](../../research/docx/styles-and-numbering.md)涵盖默认样式与编号引用。
6. [行内绘图与浮动锚点](../../research/docx/drawing-inline-anchor.md)涵盖绘图命名空间、位置与兼容分支。
7. [批注、锚点与回复](../../research/docx/comments.md)涵盖批注内容、锚点层级、末段和持久标识、人员与扩展关系。
8. [脚注与尾注](../../research/docx/footnotes-and-endnotes.md)涵盖注项、引用与标记、特殊项列表和文档级及节级编号属性。
9. [修订记录](../../research/docx/tracked-changes.md)涵盖行内与块级修订、移动范围、删除文字、结构修订和原属性快照。
10. [内容控件与元数据](../../research/docx/sdt-and-metadata.md)涵盖四种控件、数据绑定、自定义 XML 数据项、文档属性及字体表。
11. [形状、文本框与组合](../../research/docx/shapes-and-textboxes.md)涵盖形状属性、首框与后续框、组成员和 Strict 重存写法。
