# @ooxml-inspector/docx

[English](./README.md) | 中文

纯 TypeScript 的 WordprocessingML（`.docx`）只读检查包。支持打开 Transitional 与 Strict 文档，检查主文档声明、背景颜色、段落、文本片段、表格、内容控件、节属性与绘图，按需读取图片、图表、样式、编号、设置、脚注、尾注、批注、页眉、页脚、主题、字体表、自定义 XML 数据项和文档属性。

## 安装

```bash
pnpm add @ooxml-inspector/docx
```

支持 Node.js 20+、Bun 与现代浏览器，采用 ESM，无原生绑定或对等依赖。总入口包 `ooxml-inspector` 也导出 `openDocument`。

## 快速开始

```ts
import { readFileSync } from 'node:fs';
import { openDocument } from '@ooxml-inspector/docx';

const doc = openDocument(readFileSync('report.docx'));
console.log(doc.text());
for (const block of doc.blocks()) {
    if (block.kind === 'paragraph') {
        console.log(block.styleId, block.text());
    } else {
        for (const row of block.rows()) {
            for (const cell of row.cells()) console.log(cell.gridSpan, cell.text());
        }
    }
}
for (const section of doc.sections()) {
    console.log(section.header()?.blocks, section.footer('first')?.blocks);
}

const main = doc.parts.document;
console.log(main.path, main.conformance, main.background, main.body?.blocks);
console.log(doc.parts.coreProperties()?.title);
console.log(doc.parts.appProperties()?.Words);
console.log(doc.parts.customProperties()?.properties);
console.log(doc.parts.fontTable()?.fonts);
for (const item of doc.parts.customXml()) {
    console.log(item.properties?.itemId, item.xmlDocument().root.name);
}
console.log(doc.parts.styles()?.styles);
const numbering = doc.parts.numbering();
console.log(numbering?.abstractNums, numbering?.instances);
console.log(doc.parts.settings()?.evenAndOddHeaders);
console.log(doc.parts.footnotes()?.footnotes);
console.log(doc.parts.endnotes()?.endnotes);
console.log(doc.parts.theme()?.themeElements.clrScheme.name);
for (const image of doc.parts.embeddedPictures()) console.log(image.path);
for (const chart of [...doc.parts.charts(), ...doc.parts.chartExs()]) {
    console.log(chart.path, doc.parts.chartStyle(chart)?.id, doc.parts.chartColorStyle(chart)?.meth);
}
console.log(doc.diagnostics());

const tree = doc.xmlDocument();
console.log(tree.root.child('body', tree.root.namespace)?.rawStr());
```

## 检查边界

- `openDocument(bytes, options?)` 与 `FDocument.open(bytes, options?)` 按包根 `officeDocument` 关系定位主文档。`maxUncompressedBytes` 默认值为 200 MiB。
- `doc.blocks()` 按顺序返回正文直属段落和表格。`doc.paragraphs()` 与 `doc.tables()` 复用其中的对象。通过 `cell.blocks()` 逐层访问内表。`cell.gridSpan` 省略时为 `1`，超大整数保留为字符串，原始声明见 `cell.partModel.tcPr?.gridSpan`。
- `doc.text()` 和 `cell.text()` 用 `'\n'` 连接各自直属段落，保留空段，跳过表格。`paragraph.text()` 读取链接与已有域结果，按支持的命名空间选择文本片段中的兼容分支，跳过绘图、符号和域指令。`paragraph.styleId` 只反映直接声明。
- `doc.sections()` 依次返回顶层段落和正文末尾显式声明的节属性。`section.header(type?)` 与 `section.footer(type?)` 读取本节首条匹配引用。页别可选 `'default'`（默认）、`'first'` 或 `'even'`。无匹配返回 `undefined`，不按页别开关过滤，也不跨节继承。匹配的关系损坏时在访问时抛错。
- 正文缺失时 `body` 为 `undefined`，空正文为 `{ blocks: [], sectPr: undefined }`。Part Model 中的 `body.blocks` 和 `cell.partModel.blocks` 均按文档顺序收录直属段落、表格、修订容器、批注和移动范围标记。先判断 `block.type`，再访问 `block.paragraph` 或 `block.table`。
- 可通过 `body.blocks` 和 `paragraph.partModel.content` 中的 `type` 与 `content` 检查修订。Part Model 还保留删除文字、结构修订、原属性与旧网格。块和文本视图跳过包括插入在内的修订容器，不执行接受或拒绝修订操作。
- 在块和行内内容中按 `type === 'sdt'` 检查内容控件。通过 `sdtPr`、`sdtEndPr` 和 `sdtContent` 读取属性、结束字符属性和缓存内容。表格的 `sdtRows` 与行的 `sdtCells` 按需出现，`index` 是与直属行或格合并后的零基位置。块、行、格与文本视图均跳过控件。四种位置沿同一路径合计最多嵌套 32 层。
- `doc.parts.customXml()` 按主文档关系顺序读取数据项及其可选的 `properties`，无关系时返回空数组。不执行 XPath 或更新绑定。`fontTable()` 保留嵌入引用，不加载字体。`appProperties()` 与 `customProperties()` 读取包根的统计等扩展属性与自定义属性。后三个方法缺少关系时返回 `undefined`。
- `doc.parts.footnotes()?.footnotes` 与 `doc.parts.endnotes()?.endnotes` 按序保留重复编号、空注项与特殊项。关系缺失时对应方法返回 `undefined`。文档设置和节属性各自保留 `footnotePr` 与 `endnotePr`。段落文本跳过注释标记，保留后续自定义标记文字，不解析引用。
- `doc.parts.comments()?.comments` 按原序保留空批注、重复编号和批注块。批注作者见 `Comment.author`。`doc.parts.people()?.people` 提供可选的身份与在线状态信息，可能只包含部分作者。
- 通过 `doc.parts.commentsExtended()?.entries`、`doc.parts.commentsIds()?.entries` 和 `doc.parts.commentsExtensible()?.entries` 分别检查回复与完成声明、持久标识和扩展属性。各关系缺失时对应方法返回 `undefined`。门面跳过批注标记，不组装线程。
- 段落保留文本片段、书签、超链接与简单域。表格保留显式网格、行、单元格以及 `gridSpan`、`vMerge` 合并声明（Transitional 的 `hMerge` 跳过，可通过 XML Tree 查看）。缺失网格时 `tblGrid` 为 `undefined`。表格嵌套与行内容器嵌套（超链接与简单域合计）分别限制为 32 层，超限时抛出所属 Part 的错误。
- 通过 `body.sectPr` 查看末节，通过 `paragraph.pPr?.sectPr` 查看其他节。将引用的 `rId` 传给 `doc.parts.header(rId)` 或 `doc.parts.footer(rId)` 可读取直属段落与表格。跨节指向同一 Part 的引用复用同一实例。读取器不选择当前页的页眉页脚，不推导跨节继承、不求值或推算排版。
- 文本片段中的 `drawing.items` 按顺序保留行内绘图、浮动锚点与兼容分支。文本片段与绘图内的 `mc:AlternateContent` 合计最多嵌套 32 层。两处均保留全部选择项和可选回退。
- 通过行内绘图或浮动锚点的 `graphic.shape` 和 `graphic.group.items` 检查形状与组合。首框的 `shape.txbx.blocks` 保留整条文本流的块，后续框保留 `shape.linkedTxbx.id` 和 `seq`。Part Model 保留组合顺序和嵌套层级，不分配各框的可见文字。
- `embeddedPictures()`、`charts()` 与 `chartExs()` 仅遍历正文，包含嵌套表格、超链接、简单域与全部兼容分支，只取 `graphicData` 的直接载荷，跳过组合、文本框、内容控件及修订。各列表按声明顺序保留重复引用，全部成功后缓存。图片列表只取嵌入引用，不读图片字节。要定位页眉等其他来源的图片，可调用 `doc.parts.embeddedImage(header.rawPart, rId)`。
- `chartStyle(chart)` 与 `chartColorStyle(chart)` 只接受本文档加载的图表实例。图表没有对应关系时返回 `undefined`。
- `doc.parts.settings()` 与 `doc.parts.theme()` 在对应关系缺失时返回 `undefined`。设置保留缩放、默认制表位、修订跟踪、文档保护、奇偶页开关与兼容项。主题提供 DrawingML 配色、字体与格式方案。跳过的设置、图形载荷和包装元素可通过 XML Tree 查看。
- `doc.parts.styles()` 与 `doc.parts.numbering()` 按主文档关系独立加载，缺少对应关系时返回 `undefined`，成功后复用同一 Part。样式按声明顺序保留，包含重复标识与多个默认样式。编号保留抽象定义、级别和实例覆盖，不计算样式继承或编号文本。
- 编号实例缺少必填的 `w:numId` 时，`numId` 保留为 `undefined`，编号 Part 记录 `MISSING_REQUIRED_ATTRIBUTE`。实例的 `abstractNumId` 引用即使悬空也原样保留。
- `doc.xmlDocument()` 与 `main.xmlDocument()` 首次调用时建树并共享缓存。`doc.rawPart` 与 `doc.rawPackage` 提供底层 OPC 数据。`diagnostics()` 仅汇总已加载 Part 的诊断。

## 错误

主文档关系缺失、指向外部或目标不存在时抛出 `DocxError`，错误码为 `MISSING_DOCUMENT`。已检查的主文档结构或属性非法时错误码为 `INVALID_DOCUMENT`。按需访问时，关系或 Part 结构非法分别抛出 `INVALID_STYLES`、`INVALID_NUMBERING`、`INVALID_SETTINGS`、`INVALID_HEADER` 或 `INVALID_FOOTER`。页眉或页脚关系标识不存在时也抛出对应错误。

元数据关系指向外部、目标悬空、单值关系重复或已建模的声明非法时，`fontTable()` 抛出 `INVALID_FONT_TABLE`，`customXml()`（包括数据项属性）抛出 `INVALID_CUSTOM_XML`，`appProperties()` 抛出 `INVALID_APP_PROPERTIES`，`customProperties()` 抛出 `INVALID_CUSTOM_PROPERTIES`。OPC 跳过 `Target` 缺失或为空的关系条目，相关诊断见 `doc.rawPackage.diagnostics()`。内容控件错误使用所属 Part 的错误码。XML 语法错误原样透出为 `XmlError`。

脚注关系或声明非法时，`footnotes()` 抛出 `INVALID_FOOTNOTES`。尾注关系或声明非法时，`endnotes()` 抛出 `INVALID_ENDNOTES`。行内引用和注释属性错误使用所属 Part 的错误码。

批注相关的关系或声明非法时，`comments()`、`commentsExtended()`、`commentsIds()`、`commentsExtensible()` 与 `people()` 分别抛出 `INVALID_COMMENTS`、`INVALID_COMMENTS_EXTENDED`、`INVALID_COMMENTS_IDS`、`INVALID_COMMENTS_EXTENSIBLE` 或 `INVALID_PEOPLE`。锚点与段落标识错误使用所属 Part 的错误码。

主题关系或解析错误抛出 `DrawingMlError`，错误码为 `INVALID_THEME`。OPC 与 WordprocessingML 的 XML 错误原样透出。加载失败后可重试。

绘图中的 DrawingML 错误由所属 Part 的 `DocxError` 包装，原错误保留在 `cause`。图片来源或关系无效时抛出 `DocxError`（`INVALID_IMAGE`）。图表实例、关系或不可放行的图表及样式、配色结构错误抛出 `DrawingMlError`（`INVALID_CHART`），已放行的非致命偏差记录在 `doc.diagnostics()`。图表 XML 语法错误原样透出为 `XmlError`。
