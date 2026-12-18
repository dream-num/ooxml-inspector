# @ooxml-inspector/formula

[English](./README.md) | 中文

纯 TypeScript、零运行时依赖的 SpreadsheetML 公式基础工具包。

`@ooxml-inspector/formula` 对齐 ECMA-376 Part 1 §18.17 与 `[MS-XLSX]` §2.2.2，提供无损 A1 公式词法扫描（`tokenizeFormula`），完整支持工作表 / 3D / 外部工作簿前缀与表格结构化引用校验。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（纯 ESM，纯 TypeScript/JavaScript，零运行时依赖）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/formula
```

## 快速开始

```ts
import { tokenizeFormula } from '@ooxml-inspector/formula';

// OOXML 存储的公式不含前导 "="
const tokens = tokenizeFormula("SUM('Q1''s Data'!A1:B2, Table1[@[Unit Price]])");

// 无损不变量：拼接全部 token.raw 严格等于原公式文本
const reconstructed = tokens.map((token) => token.raw).join('');
console.log(reconstructed === "SUM('Q1''s Data'!A1:B2, Table1[@[Unit Price]])"); // true
```

## 公开 API

- `tokenizeFormula(source)`：单遍无损词法扫描器，返回带首尾连续 UTF-16 `TextRange`（`[start, end)`）的 `readonly FormulaToken[]`，并在词法阶段校验工作表前缀与结构化引用语法。
- `FormulaToken`、`FormulaTokenType`：纯词法 token 类型定义（`whitespace`、`number`、`string`、`error`、`ident`、`dollarAtom`、`sheetPrefix`、`structuredRef`、`operator`、`lparen`、`rparen`、`lbrace`、`rbrace`、`comma`、`semicolon`）。
- `SheetPrefix`、`StructuredRefItem`、`StructuredRefSpec`：工作表 / 3D / 外部工作簿前缀与表格结构化引用的结构化类型定义。
- `FormulaError`、`FormulaErrorCode`、`TextRange`：类型化错误类、错误码与 0-based 半开 UTF-16 字符区间。

## 许可

MIT
