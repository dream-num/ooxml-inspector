# ooxml-inspector

[English](./README.md) | 中文

面向测试、评测与导出检查的纯 TypeScript 只读 OOXML 检查总入口包，既提供高层语义查询，又无损保留底层 OOXML 细节。当前支持 SpreadsheetML（Excel，`.xlsx` / `.xlsm` / `.xltx`）与 PresentationML（PowerPoint，`.pptx` / `.pptm` / `.potx`）；WordprocessingML（Word，`.docx`）尚未支持。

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

### 配置选项与错误处理

`openWorkbook(bytes, options?)` 与 `openPresentation(bytes, options?)` 均默认限制解压总字节数为 `200 MiB`（`maxUncompressedBytes`）。需要导入完整类型或捕获类型化错误时，使用对应格式子路径：

```ts
import { openWorkbook } from 'ooxml-inspector';
import { DrawingMlError, XlsxError } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    console.log(wb.worksheetAt(0)?.name);
} catch (err) {
    if (err instanceof XlsxError || err instanceof DrawingMlError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## 导出入口与支持格式

| 入口 / 配套包 | 覆盖范围与用途 |
| --- | --- |
| `ooxml-inspector` | 导出 `openWorkbook`、`OpenWorkbookOptions`、`xlsx`、`openPresentation`、`OpenPresentationOptions`、`pptx`、`PartDiagnostic`、`PartDiagnosticCode` |
| `ooxml-inspector/xlsx` | 完整重导出 `@ooxml-inspector/xlsx` 全部公开符号与类型（支持 `.xlsx` / `.xlsm` / `.xltx`） |
| `ooxml-inspector/pptx` | 完整重导出 `@ooxml-inspector/pptx` 全部公开符号与类型（支持 `.pptx` / `.pptm` / `.potx`） |
| `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx` | 仅检查单一格式时可单独安装；详细用法、Part 一览表与使用边界见各格式包文档 |
| `@ooxml-inspector/formula` / `@ooxml-inspector/opc` / `@ooxml-inspector/xml` | 仅需公式词法/AST/引用偏移、纯 OPC 容器或纯 XML 流式读取时可单独安装 |

`.docx` 格式尚未支持。

## 许可

MIT
