# ooxml-inspector

[English](./README.md) | 中文

面向测试、评测与导出检查的纯 TypeScript 只读 OOXML 检查总入口包，既提供高层语义查询，又无损保留底层 OOXML 细节。当前支持 SpreadsheetML（Excel，`.xlsx` / `.xlsm` / `.xltx`）、PresentationML（PowerPoint，`.pptx` / `.pptm` / `.potx`）与 WordprocessingML（Word，`.docx`）。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（纯 ESM，无原生编译依赖）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add ooxml-inspector
```

## 快速开始

### 检查 Excel（`.xlsx` / `.xlsm` / `.xltx`）

```ts
import { readFileSync } from 'node:fs';
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(readFileSync('report.xlsx'));
const ws = wb.worksheet('Summary');

if (ws) {
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value, cell.formula()?.text);
    console.log(cell.style()?.font?.name, cell.style()?.numFmt.formatCode);
    console.log(ws.drawingObjects().map((o) => o.kind));
    console.log(ws.xmlDocument().findFirst('extLst')?.rawStr());
}
```

### 检查 PowerPoint（`.pptx` / `.pptm` / `.potx`）

```ts
import { readFileSync } from 'node:fs';
import { openPresentation } from 'ooxml-inspector';

const pres = openPresentation(readFileSync('slides.pptx'));

for (const slide of pres.slides()) {
    console.log(slide.slideNumber, slide.hidden, slide.objects().map((o) => o.kind));
    for (const shape of slide.shapes()) console.log(shape.name, shape.text());
    console.log(slide.parts.notesSlide()?.cSld.spTree.children);
    console.log(slide.parts.charts().length, slide.parts.chartExs().length);
}
```

### 检查 Word（`.docx`）

```ts
import { readFileSync } from 'node:fs';
import { openDocument } from 'ooxml-inspector';

const doc = openDocument(readFileSync('report.docx'));
console.log(doc.text());

for (const block of doc.blocks()) {
    if (block.kind === 'paragraph') console.log(block.styleId, block.text());
}
console.log(doc.parts.styles()?.styles.length, doc.parts.comments()?.comments.length);
console.log(doc.parts.coreProperties()?.title);
```

### 配置选项与错误处理

`openWorkbook(bytes, options?)`、`openPresentation(bytes, options?)`、`openDocument(bytes, options?)` 与 `openPackage(bytes, options?)` 均默认限制解压总字节数为 `200 MiB`（`maxUncompressedBytes`）。所有公开错误类均可直接从总入口导入：

```ts
import {
    DrawingMlError,
    OpcError,
    XlsxError,
    XmlError,
    openWorkbook,
} from 'ooxml-inspector';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    console.log(wb.worksheetAt(0)?.name);
} catch (err) {
    if (
        err instanceof XlsxError ||
        err instanceof DrawingMlError ||
        err instanceof OpcError ||
        err instanceof XmlError
    ) {
        console.error(err.code, err.message);
    }
}
```

## 导出入口与支持格式

| 入口 / 配套包 | 覆盖范围与用途 |
| --- | --- |
| `ooxml-inspector` | 导出 `openWorkbook`、`OpenWorkbookOptions`、`xlsx`、`openPresentation`、`OpenPresentationOptions`、`pptx`、`openDocument`、`OpenDocumentOptions`、`docx`、`openPackage`、`OpenPackageOptions`、`opc`、`xml`、`formula`、`XlsxError`、`PptxError`、`DocxError`、`DrawingMlError`、`OpcError`、`XmlError`、`FormulaError`、`PartDiagnostic`、`PartDiagnosticCode` |
| `ooxml-inspector/xlsx` | 完整重导出 `@ooxml-inspector/xlsx` 全部公开符号与类型（支持 `.xlsx` / `.xlsm` / `.xltx`） |
| `ooxml-inspector/pptx` | 完整重导出 `@ooxml-inspector/pptx` 全部公开符号与类型（支持 `.pptx` / `.pptm` / `.potx`） |
| `ooxml-inspector/docx` | 完整重导出 `@ooxml-inspector/docx` 全部公开符号与类型（支持 `.docx`） |
| `ooxml-inspector/opc` | 完整重导出 `@ooxml-inspector/opc` 全部公开符号与类型（ECMA-376 Part 2 OPC 容器） |
| `ooxml-inspector/xml` | 完整重导出 `@ooxml-inspector/xml` 全部公开符号与类型（流式 `XmlReader` 与按需 `XmlDocument`） |
| `ooxml-inspector/formula` | 完整重导出 `@ooxml-inspector/formula` 全部公开符号与类型（公式词法、只读 AST 与引用偏移） |
| `@ooxml-inspector/*` | 仅需单一格式或单个基础包时可独立安装 |

## 许可

MIT
