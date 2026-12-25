# `@ooxml-inspector/docx` Facade 专项设计

`openDocument(bytes, options?)` 与 `FDocument.open(bytes, options?)` 返回同一类只读门面。正文视图只包装已解析的 Part Model，不重新读取 XML，也不回写默认值或缓存。Part 级下钻用 `doc.parts`，元素级下钻用 `.partModel`。各 Part 的加载时机与错误码见[模块总览](./README.md)，跨格式约定见 [Facade 设计通用规范](../architecture.md#facade-设计通用规范)。

## 1. 正文与表格

`FBodyBlock = FParagraph | FTable`，按 `kind` 区分。正文和单元格均只包装直属段落与表格，跳过块级内容控件（`w:sdt`）、批注范围标记、修订容器和移动范围标记。行与单元格视图同样跳过控件，不提升其后代。以下数组均在首次调用时构建，后续调用返回同一数组，包括空数组。

| 方法 | 返回类型 | 读取范围 |
| --- | --- | --- |
| `FDocument.blocks()` | `readonly FBodyBlock[]` | 按文档顺序包装 `parts.document.body?.blocks`，正文省略或为空时返回 `[]` |
| `FDocument.paragraphs()` | `readonly FParagraph[]` | 从 `blocks()` 筛选 `kind === 'paragraph'`，复用原实例 |
| `FDocument.tables()` | `readonly FTable[]` | 从 `blocks()` 筛选 `kind === 'table'`，复用原实例 |
| `FTable.rows()` | `readonly FTableRow[]` | 仅包装 `Table.rows` 的直属行 |
| `FTableRow.cells()` | `readonly FTableCell[]` | 仅包装 `TableRow.cells` 的直属单元格，不拆分合并单元格 |
| `FTableCell.blocks()` | `readonly FBodyBlock[]` | 按声明顺序包装 `TableCell.blocks`，内表留在当前单元格 |
| `FDocument.sections()` | `readonly FSection[]` | 只收集正文显式的节属性，顺序见第 4 节 |

段落、表格、行、单元格的 `partModel` 分别指向原 `Paragraph`、`Table`、`TableRow`、`TableCell`。`FParagraph.styleId: string | undefined` 直接取 `partModel.pPr?.pStyle`。`FTableCell.gridSpan: number | string` 取 `partModel.tcPr?.gridSpan ?? 1`，省略时按 [ECMA-376 Part 1 §17.4.17](../../research/docx/table.md#网格与合并) 补一列。显式值原样保留，包括超出安全整数范围的十进制字符串，不据此增减网格列。

## 2. 文本投影

`FDocument.text()` 与 `FTableCell.text()` 以 `'\n'` 连接各自直属段落的 `text()`。空段落参与连接，表格不产生文本或分隔符。没有直属段落时返回空串。例如正文依次为“甲”、表格、空段、“乙”，结果为 `'甲\n\n乙'`。

`FParagraph.text()` 按声明顺序遍历[行内内容](../../research/docx/paragraph-and-run.md#文本与特殊字符)。以下映射用于确定性文本检查，不模拟分页、断字或字体渲染。

| 声明 | 处理 |
| --- | --- |
| `run`、`hyperlink`、`simpleField` | 递归进入内容，保留已存储的域结果文本，不解引用链接 |
| `text` | 原文，保留空白 |
| `tab` | `'\t'` |
| `break`（含分页、分栏）、`carriageReturn` | `'\n'` |
| `noBreakHyphen` | `'-'` |
| `softHyphen`、`symbol`、`fieldChar`、`instrText`、`drawing`、书签起止、批注范围起止、`commentReference`、`annotationRef`、`footnoteReference`、`endnoteReference`、`footnoteRef`、`endnoteRef`、`separator`、`continuationSeparator` | 不产生文本（后继自定义标记文本按独立 `text` 保留） |
| `sdt` | 跳过整个行内控件，不输出占位文字、缓存文字或分隔符 |
| `ins`、`del`、`moveFrom`、`moveTo` | 跳过整个修订容器，不进入其中的片段 |
| `moveFromRangeStart`、`moveFromRangeEnd`、`moveToRangeStart`、`moveToRangeEnd`、`delText`、`delInstrText` | 不产生文本或分隔符 |
| `Run.content` 内的 `alternateContent` | 递归读取第 3 节选中的分支 |

## 3. MCE（`mc:AlternateContent`）支持的 `Requires` 命名空间清单

按 [ECMA-376 Part 3 §10.2.1–3](../../research/docx/drawing-inline-anchor.md#兼容分支的位置) 与 [MCE 建模约定](../architecture.md#mcemcalternatecontent建模约定)，按声明顺序选首个 `requiresNamespaces` **全部**在当前清单中的 `Choice`。无匹配时选 `Fallback`，无回退则展开为空。命中空分支后停止查找。判断依据是前缀在分支作用域中解析得到的 URI，清单由主文档根命名空间决定，与 `w:conformance` 无关。

| 命名空间 | Transitional | Strict |
| --- | --- | --- |
| WordprocessingML | `http://schemas.openxmlformats.org/wordprocessingml/2006/main` | `http://purl.oclc.org/ooxml/wordprocessingml/main` |
| WordprocessingDrawing | `http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing` | `http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing` |
| DrawingML Main | `http://schemas.openxmlformats.org/drawingml/2006/main` | `http://purl.oclc.org/ooxml/drawingml/main` |
| DrawingML Picture | `http://schemas.openxmlformats.org/drawingml/2006/picture` | `http://purl.oclc.org/ooxml/drawingml/picture` |
| DrawingML Chart | `http://schemas.openxmlformats.org/drawingml/2006/chart` | `http://purl.oclc.org/ooxml/drawingml/chart` |
| Office Relationships | `http://schemas.openxmlformats.org/officeDocument/2006/relationships` | `http://purl.oclc.org/ooxml/officeDocument/relationships` |
| ChartEx `cx` | `http://schemas.microsoft.com/office/drawing/2014/chartex` | `http://schemas.microsoft.com/office/drawing/2014/chartex` |
| ChartEx `cx1` | `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex` | `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex` |

两种变体共用 [ChartEx 扩展命名空间](../../research/xlsx/drawing-alternatives.md)。支持清单变化可能影响同一文件的文本结果。所有原始分支可经 `.partModel` 或所属 Part 的 `xmlDocument()` 核对。`doc.parts.embeddedPictures()`、`charts()` 和 `chartExs()` 仍遍历全部分支，独立检查各自的关系。

## 4. 分节与错误边界

`sections()` 先按序收集正文直属段落的 `pPr.sectPr`，再追加 `body.sectPr`。每个 `FSection.partModel` 指向对应的 `SectionProperties`。保留空节声明，跳过单元格内的段落，不推导缺失的末节或继承节属性。依据见[节属性的位置与顺序](../../research/docx/sections-headers-footers.md#节属性的位置与顺序)。

| 方法 | 查找范围 | 解析入口 |
| --- | --- | --- |
| `header(type?: HeaderFooterType): HeaderPart \| undefined` | `partModel.headerReferences` | `doc.parts.header(ref.rId)` |
| `footer(type?: HeaderFooterType): FooterPart \| undefined` | `partModel.footerReferences` | `doc.parts.footer(ref.rId)` |

页别取 `'default'`（省略参数时）、`'first'` 或 `'even'`。只取本节首条同类型引用，无匹配返回 `undefined`。不检查 `evenAndOddHeaders` 或 `titlePg`，不跨节查找。重复页别时取首条是检查接口的约定，规范与 XSD 的差异见[页眉、页脚与页别](../../research/docx/sections-headers-footers.md#页眉页脚与页别)。

枚举节时不加载关联 Part。访问匹配项时复用 `DocumentParts` 的目标缓存。关系缺失、类型不符、外部目标、悬空目标或非法 Part 结构在访问时抛出 `DocxError`（`INVALID_HEADER` 或 `INVALID_FOOTER`），不继续尝试后续匹配项。加载失败可重试。`OpcError` 与 `XmlError` 原样透出。

## 5. 候选能力（未纳入当前契约）

- 样式继承需要确定默认样式和覆盖顺序。可用 `styleId` 与 `doc.parts.styles()` 检查声明。
- 编号展开需要跟踪级别、覆盖和重启。可核对 `pPr.numPr` 和 `doc.parts.numbering()`。
- 域求值依赖域类型和上下文。可通过 `.partModel.content` 分别检查指令和已有结果。
- 跨节页眉页脚继承需要结合页别开关和前节声明。可逐节读取引用并检查 `doc.parts.settings()`。
