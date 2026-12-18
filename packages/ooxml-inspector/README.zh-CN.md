# ooxml-inspector

[English](./README.md) | 中文

纯 TypeScript 实现的只读 OOXML 检查总入口包，既提供高层语义查询，又无损保留底层 OOXML 细节，面向程序化读取、单元测试、评测系统与导出检查。

当前支持 SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`，底层由 `@ooxml-inspector/xlsx` 提供）与 PresentationML 演示文稿、幻灯片、备注页、版式、母版、主题与图表检查（`.pptx` / `.pptm` / `.potx`，底层由 `@ooxml-inspector/pptx` 提供）；WordprocessingML（`.docx`）尚未支持。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add ooxml-inspector
```

## 快速开始

```ts
import { readFileSync } from 'node:fs';
import { openWorkbook } from 'ooxml-inspector';

const bytes = readFileSync('report.xlsx');
const wb = openWorkbook(bytes);
const ws = wb.worksheet('Sheet1');

if (ws) {
    const cell = ws.cell('A1');
    console.log(cell.valueType, cell.value);
}
```

通过根入口打开演示文稿，按文档顺序检查母版、版式、主题，以及每页的页码、隐藏状态、画布对象、形状文本、备注页、版式、母版、主题与普通图表。

```ts
import { readFileSync } from 'node:fs';
import { openPresentation } from 'ooxml-inspector';

const pres = openPresentation(readFileSync('slides.pptx'));
console.log(pres.parts.slideMasters(), pres.parts.slideLayouts(), pres.parts.theme());
for (const slide of pres.slides()) {
    console.log(slide.slideNumber, slide.hidden, slide.objects().map(o => o.kind));
    for (const shape of slide.shapes()) console.log(shape.name, shape.text());
    console.log(slide.parts.notesSlide()?.cSld.spTree.children);
    console.log(slide.parts.slideLayout()?.cSld.name, slide.parts.slideMaster()?.clrMap, slide.parts.theme());
    console.log(slide.slideId, slide.parts.slide.cSld.spTree.children, slide.parts.charts());
}
```

## 三层检查视图（Facade → Part Model → XML Tree）

按当前检查任务的粒度选择视图：常见查询直接用 **Facade**，需要核对原始 OOXML 属性时下钻 **Part Model**，检查未建模特性或私有扩展时按需展开 **XML Tree**（配合底层 OPC `Package`）。

| 视图 | 适用场景 | 入口与特性 |
| --- | --- | --- |
| **Facade**（`F*` 高层语义） | 查页签、普通工作表、图表工作表、激活页签、定义名称、样式、表格、区域矩阵、单元格值、公式、超链接、数据验证和条件格式（标准与 x14）、批注、绘图对象、行列、合并区域 | `FWorkbook`、`FWorksheet`、`FChartsheet`、`FSheet`、`FRange`、`FCell`、`FRow`、`FCol`、`FFormula`、`FDrawingObject`（`FDrawingShape`、`FDrawingPicture`、`FDrawingConnector`、`FDrawingGroupShape`、`FDrawingGraphicFrame`、`FDrawingContentPart`）、`FDeclaredStyle`、`FStyle`、`FNamedStyle`、`FDifferentialStyle`、`FNumberFormat`、`FFont`、`FFill`、`FBorder`、`FAlignment`、`FProtection`、`FStyleColor`、`FHyperlink`、`FDataValidation`、`FConditionalFormatting`、`FConditionalFormattingRule`、`FComment`、`FThreadedComment`；大小写不敏感查找、稀疏坐标定位、MCE 分支展开与跨 Part 语义解引用 |
| **Part Model**（OOXML 忠实模型） | Facade 未封装、核对原始 OOXML 属性（样式、主题、绘图、图表、富文本 runs、冻结窗格、筛选、条件格式、数据验证、表格、批注、线程批注、metadata、calcChain、文档属性、外部链接、图表页签等），或读取 Part 级 `extLst` 扩展 | `wb.parts.*`、`ws.parts.*`、`cs.parts.*` 及元素级 `.partModel`；流式直出纯数据对象，1:1 对齐 OOXML 命名，省略属性保持 `undefined`，Part 级 `extLst` 提供强类型分支与 `XmlNode` 无损回退 |
| **XML Tree**（按需只读树） | 检查未建模特性、`<mc:AlternateContent>`、子元素级扩展或包内其他 Part | `xmlDocument()` 按需懒解析并缓存命名空间感知的 `XmlDocument` / `XmlNode`；`wb.rawPackage` 直接访问整包任意条目与 `.rels` |

## 常见检查示例

### 1. Facade：检查单元格、公式与布局

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // 单元格语义值、公式、跨 Part 反查，以及经 .partModel 下钻原始 OOXML 属性
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value, cell.formula()?.text);
    console.log(cell.hyperlink()?.target, cell.comment()?.author, cell.comment()?.text);
    console.log(cell.partModel?.t, cell.partModel?.s);

    // 工作表范围、区域矩阵、布局与合并单元格
    console.log(
        cell.style()?.font?.name,
        cell.style()?.numFmt.formatCode,
        cell.style()?.namedStyle?.name,
        cell.declaredStyle()?.index,
        ws.row(2).declaredStyle()?.index,
        ws.col('C').declaredStyle()?.index,
    );
    console.log(ws.dimension()?.ref, ws.usedRange()?.ref);
    console.log(ws.range('A1:C3').values());
    console.log(ws.col('A').width, ws.row(2).height, ws.mergedRanges().map((m) => m.ref));

    // 稀疏遍历全部真实存在的单元格
    for (const c of ws.iterCells()) {
        const formula = c.formula();
        if (formula) {
            console.log(c.ref, formula.type, formula.text, c.value);
        }
    }
}

// 全页签视图与工作簿级查找（大小写不敏感）
const active = wb.activeSheet();
console.log(active?.kind, active?.name, active?.tabIndex);
console.log(wb.definedName('TaxRate', { sheet: 'Summary' })?.text);
console.log(wb.table('SalesTable')?.worksheet.name);
```

### 2. Part Model：检查样式、工作表特性、表格与批注

Facade 未直接封装的特性或需要核对原始 OOXML 字段时，直接访问 Part Model。关联 Part（样式表、表格、批注等）只在首次调用对应方法时按需流式解析并缓存。

```ts
import { openWorkbook } from 'ooxml-inspector';
import { richTextToPlainText } from 'ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // 按单元格样式索引 s 读取样式表（cellXfs -> fonts / fills / borders / numFmts）
    const styles = wb.parts.styles();
    const s = ws.cell('A1').partModel?.s;
    const xf = s !== undefined ? styles?.cellXfs[s] : undefined;
    const font = xf?.fontId !== undefined ? styles?.fonts[xf.fontId] : undefined;
    console.log(xf?.numFmtId, font?.name, font?.sz, font?.b);

    // 经 ws.parts 访问工作表冻结窗格、筛选与条件格式
    console.log(ws.parts.worksheet.sheetViews[0]?.pane?.state);
    console.log(ws.parts.worksheet.autoFilter?.ref);
    console.log(ws.parts.worksheet.conditionalFormattings.length);

    // 表格、旧式批注（含富文本）与线程批注（经 ws.parts 按需解析）
    for (const table of ws.parts.tables()) {
        console.log(table.displayName, table.ref, table.tableColumns.map((col) => col.name));
    }
    const comments = ws.parts.comments();
    console.log(
        comments?.authors,
        comments?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]),
    );
    console.log(ws.parts.threadedComments()?.threadedComments.map((tc) => [tc.ref, tc.text]));
}

// 工作簿级文档属性、定义名称与计算配置（统一经 wb.parts 访问）
console.log(wb.parts.coreProperties()?.title, wb.parts.extendedProperties()?.Application);
console.log(wb.parts.workbook.definedNames.map((dn) => [dn.name, dn.text]));
console.log(wb.parts.workbook.calcPr?.calcMode);
```

### 3. XML Tree 与 OPC：检查未建模特性、私有扩展与任意 Part

遇到规范扩展区块（如 `<extLst>`、`<mc:AlternateContent>`）或任意未建模 Part（如 `customXml/item1.xml`）时，无需退回手写 ZIP 解包，直接按需获取该 Part 的 XML Tree 或底层 OPC `Part`：

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // 首次调用 xmlDocument() 时按需解析并缓存当前 Part 的 XmlDocument
    const extLst = ws.xmlDocument().findFirst('extLst');
    if (extLst) {
        console.log(extLst.rawStr());
    }
}

// 直接访问底层 OPC Package 中的任意 Part 与关系
const customXml = wb.rawPackage.part('/customXml/item1.xml');
if (customXml) {
    console.log(customXml.contentType, customXml.text());
}
```

### 4. 配置选项与错误处理

`openWorkbook(bytes, options?)` 默认限制解压总字节数为 200 MiB（`maxUncompressedBytes`）。需要导入完整类型或捕获类型化错误时，从 `ooxml-inspector/xlsx` 子路径导入：

```ts
import { openWorkbook } from 'ooxml-inspector';
import { XlsxError, type FWorksheet, type StylesPart } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    const ws: FWorksheet | undefined = wb.worksheetAt(0);
    const styles: StylesPart | undefined = wb.parts.styles();
    console.log(ws?.name, styles?.cellXfs.length);
} catch (err) {
    if (err instanceof XlsxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## 公开导出与子包

- **根入口（`ooxml-inspector`）**：导出 `openWorkbook`、`OpenWorkbookOptions`、`xlsx`（`@ooxml-inspector/xlsx`）、`openPresentation`、`OpenPresentationOptions` 与 `pptx`（`@ooxml-inspector/pptx`）。
- **子路径（`ooxml-inspector/xlsx`、`ooxml-inspector/pptx`）**：分别完整重导出 `@ooxml-inspector/xlsx` 与 `@ooxml-inspector/pptx` 的全部公开符号（具体字段定义以 `.d.ts` 与 IDE 补全为准）。
- **独立底层包**：仅需检查纯 OPC 容器、纯 XML 文档或 SpreadsheetML 公式时，可单独安装 `@ooxml-inspector/opc`、`@ooxml-inspector/xml` 或 `@ooxml-inspector/formula`；仅需单一格式时也可直接安装 `@ooxml-inspector/xlsx` 或 `@ooxml-inspector/pptx`。

## 支持格式

| 格式 | 状态 | 对应子包 |
| --- | --- | --- |
| `.xlsx` / `.xlsm` / `.xltx` | 已支持 | `@ooxml-inspector/xlsx` |
| `.pptx` / `.pptm` / `.potx` | `FPresentation`、`FSlide`、`FSlideObject`（`FShape`、`FPicture`、`FConnector`、`FGroupShape`、`FGraphicFrame`、`FContentPart`）、`NotesSlidePart`、`NotesMasterPart`、`HandoutMasterPart`、`SlideLayoutPart`、`SlideMasterPart`、`ThemePart`、`slide.parts.charts()` 与 `slide.parts.chartExs()` | `@ooxml-inspector/pptx` |
| `.docx` | 尚未支持 | — |

## 许可

MIT
