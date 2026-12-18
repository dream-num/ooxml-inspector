# @ooxml-inspector/formula

[English](./README.md) | 中文

纯 TypeScript、零运行时依赖的 SpreadsheetML 公式词法扫描器与只读 AST 解析器。

`@ooxml-inspector/formula` 对齐 ECMA-376 Part 1 §18.17 与 `[MS-XLSX]` §2.2.2（运算符优先级结合 Excel 实测校准），提供两项核心能力：
- **无损 A1 词法扫描（`tokenizeFormula`）**：单遍扫描保留全部空白与首尾连续 UTF-16 `TextRange`，并在词法阶段校验工作表 / 3D / 外部工作簿前缀与表格结构化引用。
- **只读 AST 解析（`parseFormula`）**：递归下降 + Pratt 优先级解析，产出可安全 `JSON.stringify` 的无循环父指针 AST（`FormulaExpr`），支持空白交集与 `LOG10(...)`/单元格消歧、网格上限与矩形数组常量校验，以及溢出 `#`、隐式交集 `@` 与高阶调用。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（纯 ESM，纯 TypeScript/JavaScript，零运行时依赖）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/formula
```

## 快速开始

```ts
import { parseFormula, tokenizeFormula } from '@ooxml-inspector/formula';

// OOXML 存储的公式不含前导 "="
const source = "SUM('Q1''s Data'!A1:B2, [1]!Sales[[#This Row],[Unit Price]])";

// 无损不变量：拼接全部 token.raw 严格等于原公式文本
const tokens = tokenizeFormula(source);
console.log(tokens.map((token) => token.raw).join('') === source); // true

// 只读 AST 解析
const ast = parseFormula(source);
console.log(ast.type); // 'CallExpr'
```

## 公开 API

- `tokenizeFormula(source)`：单遍无损词法扫描器，返回带首尾连续 UTF-16 `TextRange`（`[start, end)`）的 `readonly FormulaToken[]`。
- `parseFormula(source, options?)`：将不含前导 `=` 的 A1 公式解析为只读 `FormulaExpr` AST，支持配置 `maxRow`（默认 `1048576`）、`maxCol`（默认 `16384`）与 `maxDepth`（默认 `256`）。
- `FormulaToken`、`FormulaTokenType`、`SheetPrefix`、`StructuredRefItem`、`StructuredRefSpec`：词法 token、工作表 / 3D / 外部工作簿前缀与表格结构化引用类型定义。
- `FormulaExpr`、`ArrayItemExpr`、`NumberLiteral`、`StringLiteral`、`BooleanLiteral`、`ErrorLiteral`、`BinaryOperator`、`UnaryOperator`、`PostfixOperator`、`ParseFormulaOptions`：AST 节点、运算符与解析配置类型定义。
- `FormulaError`、`FormulaErrorCode`、`TextRange`：类型化错误类、错误码与 0-based 半开 UTF-16 字符区间。

## 许可

MIT
