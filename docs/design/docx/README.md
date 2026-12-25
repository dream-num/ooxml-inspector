# `@ooxml-inspector/docx` 模块总体设计

`@ooxml-inspector/docx` 是面向程序化读取、单元测试、评测与导出检查的 Word（`.docx`）只读检查入口。打开文档时按包根关系定位主文档，读取根声明、背景颜色与正文直属段落。未建模内容可经主文档 XML Tree 检查。

- [整体架构](../architecture.md) · [规范术语](../../../CONTEXT.md) · [功能地图](../../status/docx.md)
- [XML 底座](../xml.md) · [OPC 容器](../opc.md) · [DrawingML 共享层](../drawingml/README.md)
- [样张清单](../../../packages/docx/tests/fixtures/README.md) · [规范与实测档案](../../research/README.md)

## 1. 三层检查视图与职责边界

```mermaid
flowchart TB
    entry["src/index.ts（最小公开导出面）"]
    facade["src/facade/document（FDocument）"]
    parts["src/parts/document（DocumentPart）"]
    common["src/common 与 src/errors.ts（命名空间、词法、Part 基础字段与错误）"]
    entry --> facade
    entry --> parts
    facade --> parts
    parts --> shared["src/parts/shared（段落、文本片段与属性读取器）"]
    shared --> common
    parts --> common
```

- **Facade** 通过 `FDocument` 组织包级关系、主文档与核心属性。`PartStore` 按解析器与路径复用成功加载的 Part，按路径聚合诊断。
- **Part Model** 用 `readXmlBytes` 流式读取单个 Part，保留已建模声明与省略态。`PartParseContext` 收集该 Part 的诊断。常规子元素只含只读数据，不持有 `XmlNode`。
- **XML Tree 与 OPC** 通过 `xmlDocument()` 查看未建模内容和源码切片，`rawPart` 与 `rawPackage` 提供底层字节与关系图。未建模位置的 `mc:AlternateContent` 整体跳过，不选择生效分支。

## 2. Part Model 按需加载与缓存

| OOXML Part（常见路径） | 顶层类型 | 访问入口 | 加载时机与缓存 |
| --- | --- | --- | --- |
| `word/document.xml` | `DocumentPart` | `doc.parts.document` | 打开时沿 Transitional 或 Strict 的包根 `officeDocument` 内部关系定位并解析，交给 `PartStore` 登记 |
| `docProps/core.xml` | `CoreProperties` | `doc.parts.coreProperties()` | 首次调用沿包根核心属性关系加载，由 OPC `Package` 缓存。缺少关系时返回 `undefined` |

两条路径均由关系目标决定，不猜测文件名。与 PPTX 入口一致，主文档使用首条匹配的包根关系。主文档的 `xmlDocument()` 从解析时留存的私有字节快照建树，首次成功后复用，失败可重试。

## 3. Part Model 关键规则

### 3.1 主文档与背景

- 根须为 Transitional 或 Strict 的 `w:document`。按根的命名空间 URI 和本地名匹配元素与属性。无前缀属性不继承默认命名空间。`w:conformance` 仅接受 `strict`、`transitional`，省略保留 `undefined`，声明不改变宿主命名空间。
- 按 `CT_Document` 顺序读取可选 `w:background`、可选 `w:body`，各至多一次。拒绝未知宿主子元素，跳过非宿主子树。
- 省略背景为 `undefined`，显式空背景保留对象。`color` 保留 `auto` 或六位 RGB，`themeColor` 按 `ST_ThemeColor` 校验，`themeTint` 与 `themeShade` 保留两位十六进制。按[第 2 级](../architecture.md#part-model-校验宽严分级)采用两套 XSD 的独立可选声明，允许缺少主题色时单独出现色调属性，不记诊断。[正文与 XSD 存在差异](../../research/docx/document.md#主文档与正文)，该组合在 Word 中的打开行为`未实测`（首轮主文档调研聚焦包入口与正文边界，未单独构造背景色调组合）。保留各项声明，不解析主题或合成颜色。允许一个 `w:drawing`，跳过绘图和 VML 载荷。

### 3.2 正文边界

`DocumentPart.body` 缺失时为 `undefined`，显式空正文为 `{ blocks: [] }`。`CT_Body` 先接受零到多个 `EG_BlockLevelElts`，包括交错的段落、表格、块级包装、范围标记、修订、数学对象和 `altChunk`，再接受至多一个末节 `w:sectPr`。拒绝直属 `w:r`、重复末节及末节后的块。段落内部的节属性不占用末节位置。

`DocumentBody.blocks` 只按文档顺序收录直属段落，返回 `{ type: 'paragraph', paragraph }`。跳过表格、块级包装和节属性，不提升其中的段落，因此空列表也可能对应仅有未建模块的正文。省略末节与显式空末节在 [Word 重存时页面参数不同](../../research/docx/document.md#边界输入读取与重存)，不推导页面设置。乱序重存实验未监测修复提示，缺少第 3 级放行依据，仍按 XSD 校验。

### 3.3 共享段落、文本片段与属性

`parts/shared/` 的四个读取器接受定位到容器的 `XmlReader` 和宿主上下文 `{ ns, relNs, isStrict, errorCode, partPath, ctx }`。宿主按根命名空间选择关系属性命名空间和词法，传入本 Part 的错误码、路径和诊断上下文。读取器不依赖主文档，供单元格、页眉页脚、样式和编号等宿主复用。

- `Paragraph.pPr` 和 `Run.rPr` 各至多一次，须在内容前。跳过的宿主内容也占据顺序位置。保留空段落、空片段、空属性容器与省略的区别。
- `Paragraph.content` 保留 `run`（通过 `.run` 访问）、书签起止、超链接与简单域。后两者递归保留 `content`，合计最多嵌套 32 层，超过时抛宿主错误。仅 Transitional 简单域可在结果前带一个 `fldData`。不检查书签配对、关系目标或域结果。
- `Run.content` 逐项保留文本、制表、换行、两种连字符、符号、复杂域字符与指令文本。`preserveSpace` 只反映节点自身的 `xml:space`，`preserve` 为真，`default` 为假，省略为 `undefined`。不裁剪、拼接、继承空白设置或把 `cr` 改为 `br`。未建模的修订、包装、绘图等子树不进入内容列表。
- `ParagraphProperties` 按声明顺序读取段落样式、分页开关、编号、行号开关、边框、底纹、制表位、间距、缩进、对齐、大纲级别和段落标记的 `rPr`。`sectPr` 仅校验位置和基数，位于可选 `rPr` 之后、可选 `pPrChange` 之前。保留 `hanging` 与 `firstLine` 各自声明，不计算优先级。Strict 不接受物理方向的缩进属性和对齐枚举。
- `RunProperties` 复用于片段和段落标记，读取样式、字体、开关、颜色、字距、字号、突出显示、下划线、底纹和垂直对齐。根据[属性声明与规范差异](../../research/docx/paragraph-and-run.md#段落与文本片段属性)，基础属性不要求固定顺序。重复的已建模属性会造成单值歧义，按正文拒绝。按[第 2 级](../architecture.md#part-model-校验宽严分级)保留 XSD 允许的大纲级别整数；文本颜色、下划线颜色与底纹属性按各自 XSD 定义独立保留可选字段，不推导默认值。重复属性、极值及独立主题色调组合的 Word 修复行为`未实测`（首轮调研聚焦常规文本与样式重存，未构造此类边界输入）。

### 3.4 通用词法

- `CT_OnOff` 元素省略时调用方保留 `undefined`。仅在元素存在时读取 `w:val`，省略属性为真，空串非法。Strict 允许 `1`、`0`、`true`、`false`，Transitional 另允许 `on`、`off`。
- `ST_DecimalNumber` 无 32 位限制，`ST_UnsignedDecimalNumber` 校验至 `18446744073709551615`。安全整数返回 `number`，更大绝对值保留十进制字符串，避免精度损失。
- 无后缀的 twip、半磅、八分之一磅均保留整数和各自单位。两种 twip 与半磅另接受 `mm`、`cm`、`in`、`pt`、`pc`、`pi` 后缀并保留字符串，仅有符号 twip 接受负长度。按第 2 级接受[零和规范示例中的负有符号长度](../../research/docx/paragraph-and-run.md#数值单位与词法)（Word 对零值与负长度极值的表现`未实测`，首轮实测仅覆盖常规字号与单位重存），不换算或舍入。词法函数只供包内解析器使用。

## 4. 已确认的 Facade 契约

`openDocument(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument` 与 `FDocument.open` 等价，打开选项沿用 `OpenPackageOptions`。

| 成员 | 契约 |
| --- | --- |
| `parts` | `DocumentParts`，仅含上表的 `document` 和 `coreProperties()` |
| `rawPackage` / `rawPart` | 当前 OPC 包与主文档 Part，后者与 `parts.document.rawPart` 相同 |
| `diagnostics()` | 只读聚合已加载 Part 的诊断，不触发额外解析 |
| `xmlDocument()` | 与 `parts.document.xmlDocument()` 共享缓存 |

不提供全文拼接、段落或表格遍历、样式继承、编号计算、页眉页脚选择、图片解引用或布局推断。下列专题档案说明规范与观察范围，不构成额外公开契约。

## 5. 错误边界（`DocxError` 与下层错误透出）

| 错误码 | 触发条件 |
| --- | --- |
| `MISSING_DOCUMENT` | 包根缺少 `officeDocument` 关系、关系指向外部或目标不存在。悬空内部目标附规范化路径 |
| `INVALID_DOCUMENT` | 主文档根、已建模属性词法或已检查的子元素顺序、基数和位置非法，附 Part 路径 |

[错误码定义](../../../packages/docx/src/errors.ts)中的样式、编号、设置、页眉、页脚和图片错误码已预留，当前入口不加载这些资源。容器、解压限制和核心属性错误沿用 `OpcError`，XML 语法和解码错误沿用 `XmlError`。格式包重导出 `DrawingMlError`，跳过的绘图载荷不触发 DrawingML 解析。

## 6. 解析规则实测依据索引

1. [主文档](../../research/docx/document.md)涵盖包入口、命名空间、背景和正文顺序。
2. [段落与文本片段](../../research/docx/paragraph-and-run.md)涵盖属性顺序、开关省略、数值、长度、特殊字符、书签、超链接和域。
3. [表格](../../research/docx/table.md)涵盖网格、合并和单元格内容约束。
4. [节、页眉页脚与设置](../../research/docx/sections-headers-footers.md)涵盖节属性位置、关系与开关。
5. [样式与编号](../../research/docx/styles-and-numbering.md)涵盖默认样式与编号引用。
6. [行内绘图与浮动锚点](../../research/docx/drawing-inline-anchor.md)涵盖绘图命名空间、位置与兼容分支。
