# ooxml-inspector

[English](./README.md) | 中文

纯 TypeScript 实现的只读 OOXML 检查总入口包。

当前支持 SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`，由 `@ooxml-inspector/xlsx` 提供）；WordprocessingML（`.docx`）与 PresentationML（`.pptx`）尚未支持。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add ooxml-inspector
```

## 快速开始

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Sheet1');

if (sheet) {
    // 常规检查用 Facade，原始属性下钻 Part，未建模扩展下钻 rawXml() / rawPackage
    console.log(sheet.cellValue('A1')?.value);
    console.log(sheet.part.autoFilter?.ref);
    console.log(sheet.rawXml().root.name);
}
```

## 公开导出

- 根入口（`ooxml-inspector`）：
  - `openWorkbook(bytes, options?)` 与 `OpenWorkbookOptions`：`.xlsx` / `.xlsm` / `.xltx` 便捷入口。
  - `xlsx`：`@ooxml-inspector/xlsx` 命名空间重导出。
- 子路径（`ooxml-inspector/xlsx`）：
  - 完整重导出 `@ooxml-inspector/xlsx` 的全部公开符号（Facade、忠实 Part 模型与错误类型；用法见 `@ooxml-inspector/xlsx`）。

## 支持格式

| 格式 | 状态 | 对应子包 |
| --- | --- | --- |
| `.xlsx` / `.xlsm` / `.xltx` | 已支持 | `@ooxml-inspector/xlsx` |
| `.docx` | 尚未支持 | — |
| `.pptx` | 尚未支持 | — |

## 许可

MIT
