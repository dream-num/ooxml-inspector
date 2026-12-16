# ooxml-inspector

[English](./README.md) | 中文

纯 TypeScript 实现的只读 OOXML 检查总入口包，既提供高层语义查询，又无损保留底层 OOXML 细节，面向程序化读取、单元测试、评测系统与导出检查。

当前支持 SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`，底层由 `@ooxml-inspector/xlsx` 提供）；WordprocessingML（`.docx`）与 PresentationML（`.pptx`）尚未支持。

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
const sheet = wb.sheet('Sheet1');

if (sheet) {
    const val = sheet.cellValue('A1');
    console.log(val?.valueType, val?.value);
}
```

## 三层检查视图（Facade → Part Model → XML Tree）

按当前检查任务的粒度选择视图：常见查询直接用 **Facade**，需要核对原始 OOXML 属性时下钻 **Part Model**，检查未建模特性或私有扩展时按需展开 **XML Tree**（配合底层 OPC `Package`）。

| 视图 | 适用场景 | 入口与特性 |
| --- | --- | --- |
| **Facade**（高层语义） | 查工作表、单元格值、公式、行列、合并区域 | `Workbook`、`Sheet`、`resolveCellValue()`；稀疏坐标查找与跨 Part 语义值解析（共享字符串解引用、数值/布尔、缓存空串区分） |
| **Part Model**（OOXML 忠实模型） | Facade 未封装，或需核对原始 OOXML 属性（样式、主题、绘图、图表、富文本 runs、冻结窗格、筛选、条件格式、数据验证、表格、批注、线程批注、metadata、calcChain、文档属性、外部链接、图表页签等） | `wb.part`、`sheet.part`、`wb.stylesPart()`、`wb.sharedStringsPart()`、`wb.themePart()`、`wb.metadataPart()`、`wb.calcChainPart()`、`wb.coreProperties()`、`wb.extendedPropertiesPart()`、`wb.customPropertiesPart()`、`wb.externalLinkParts()`、`wb.chartsheetParts()`、`wb.chartsheetDrawingPart(cs)`、`wb.drawingChartParts(drawing)`、`wb.personsPart()`、`sheet.tableParts()`、`sheet.commentsPart()`、`sheet.threadedCommentsPart()`、`sheet.drawingPart()`、`sheet.chartParts()`；流式直出纯数据对象，1:1 对齐 OOXML 命名，省略属性保持 `undefined` |
| **XML Tree**（按需只读树） | 检查未建模特性、`<extLst>` 扩展或包内其他 Part | `xmlDocument()` 按需懒解析并缓存命名空间感知的 `XmlDocument` / `XmlNode`；`wb.rawPackage` 直接访问整包任意条目与 `.rels` |

## 常见检查示例

### 1. Facade：检查单元格、公式与布局

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // 单元格原始 OOXML 属性（t、s、cm、vm、v、f）与跨 Part 语义值
    const cell = sheet.cell('C2');
    const val = sheet.cellValue('C2');
    console.log(cell?.t, cell?.s, cell?.f?.text, cell?.f?.t);
    console.log(val?.valueType, val?.value, val?.hasCachedValue);

    // 工作表布局与合并单元格
    console.log(sheet.dimension?.ref);
    console.log(sheet.col(1)?.width, sheet.row(2)?.ht, sheet.row(2)?.customHeight);
    console.log(sheet.mergeCells.map((m) => m.ref));

    // 遍历全部非空单元格
    sheet.forEachCell((c) => {
        if (c.f) {
            console.log(c.ref, c.f.text);
        }
    });
}
```

### 2. Part Model：检查样式、工作表特性、表格与批注

Facade 未直接封装的特性或需要核对原始 OOXML 字段时，直接访问 Part Model。关联 Part（样式表、表格、批注等）只在首次调用对应方法时按需流式解析并缓存。

```ts
import { openWorkbook } from 'ooxml-inspector';
import { richTextToPlainText } from 'ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // 按单元格样式索引 s 读取样式表（cellXfs -> fonts / fills / borders / numFmts）
    const styles = wb.stylesPart();
    const cell = sheet.cell('A1');
    const xf = cell?.s !== undefined ? styles?.cellXfs[cell.s] : undefined;
    const font = xf?.fontId !== undefined ? styles?.fonts[xf.fontId] : undefined;
    console.log(xf?.numFmtId, font?.name, font?.sz, font?.b);

    // 工作表冻结窗格、筛选与条件格式
    console.log(sheet.part.sheetViews[0]?.pane?.state);
    console.log(sheet.part.autoFilter?.ref);
    console.log(sheet.part.conditionalFormattings.length);

    // 表格、旧式批注（含富文本）与线程批注（按工作表 .rels 关系按需解析）
    for (const table of sheet.tableParts()) {
        console.log(table.displayName, table.ref, table.tableColumns.map((col) => col.name));
    }
    const comments = sheet.commentsPart();
    console.log(
        comments?.authors,
        comments?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]),
    );
    console.log(sheet.threadedCommentsPart()?.threadedComments.map((tc) => [tc.ref, tc.text]));
}

// 工作簿级文档属性、定义名称与计算配置
console.log(wb.coreProperties()?.title, wb.extendedPropertiesPart()?.Application);
console.log(wb.part.definedNames.map((dn) => [dn.name, dn.text]));
console.log(wb.part.calcPr?.calcMode);
```

### 3. XML Tree 与 OPC：检查未建模特性、私有扩展与任意 Part

遇到规范扩展区块（如 `<extLst>`、`<mc:AlternateContent>`）或尚未建模的 Part（如 `xl/pivotTables/pivotTable1.xml`）时，无需退回手写 ZIP 解包，直接按需获取该 Part 的 XML Tree 或底层 OPC `Part`：

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // 首次调用 xmlDocument() 时按需解析并缓存当前 Part 的 XmlDocument
    const extLst = sheet.xmlDocument().findFirst('extLst');
    if (extLst) {
        console.log(extLst.rawStr());
    }
}

// 直接访问底层 OPC Package 中的任意 Part 与关系
const pivot = wb.rawPackage.part('/xl/pivotTables/pivotTable1.xml');
if (pivot) {
    console.log(pivot.contentType, pivot.text());
}
```

### 4. 配置选项与错误处理

`openWorkbook(bytes, options?)` 默认限制解压总字节数为 200 MiB（`maxUncompressedBytes`）。需要导入完整类型或捕获类型化错误时，从 `ooxml-inspector/xlsx` 子路径导入：

```ts
import { openWorkbook } from 'ooxml-inspector';
import { XlsxError, type Sheet, type StylesPart } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    const sheet: Sheet | undefined = wb.sheetAt(0);
    const styles: StylesPart | undefined = wb.stylesPart();
    console.log(sheet?.name, styles?.cellXfs.length);
} catch (err) {
    if (err instanceof XlsxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## 公开导出与子包

- **根入口（`ooxml-inspector`）**：导出 `openWorkbook`、`OpenWorkbookOptions` 与 `xlsx`（`@ooxml-inspector/xlsx` 命名空间）。
- **子路径（`ooxml-inspector/xlsx`）**：完整重导出 `@ooxml-inspector/xlsx` 的全部公开符号（Facade、Part Model、辅助函数、`XlsxError` 与 `DrawingMlError`；具体字段定义以 `.d.ts` 与 IDE 补全为准）。
- **独立底层包**：仅需检查纯 OPC 容器或纯 XML 文档时，可单独安装 `@ooxml-inspector/opc` 或 `@ooxml-inspector/xml`；仅需 SpreadsheetML 时也可直接安装 `@ooxml-inspector/xlsx`。

## 支持格式

| 格式 | 状态 | 对应子包 |
| --- | --- | --- |
| `.xlsx` / `.xlsm` / `.xltx` | 已支持 | `@ooxml-inspector/xlsx` |
| `.docx` | 尚未支持 | — |
| `.pptx` | 尚未支持 | — |

## 许可

MIT
