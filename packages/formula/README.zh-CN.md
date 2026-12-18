# @ooxml-inspector/formula

[English](./README.md) | 中文

纯 TypeScript、零运行时依赖的 SpreadsheetML 公式词法扫描器、只读 AST 解析器与无损引用偏移基础包。

`@ooxml-inspector/formula` 对齐 ECMA-376 Part 1 §18.17 与 `[MS-XLSX]` §2.2.2（运算符优先级、结构化引用 XML 规则与引用偏移越界行为均结合真实 Excel 实测校准），提供三项核心能力：
- **无损 A1 词法扫描（`tokenizeFormula`）**：单遍扫描保留全部空白与首尾连续 UTF-16 `TextRange`，并在词法阶段校验工作表 / 3D / 外部工作簿前缀与表格结构化引用。
- **只读 AST 解析（`parseFormula`）**：递归下降 + Pratt 优先级解析，产出可安全 `JSON.stringify` 的无循环父指针 AST（`FormulaExpr`），支持空白交集与 `LOG10(...)`/单元格消歧、网格上限与矩形数组常量校验，以及溢出 `#`、隐式交集 `@` 与高阶调用。
- **无损引用偏移（`shiftFormula`）**：基于 AST 语义定位与原串 Span Patching，仅替换坐标变动或越界退化的区间，原样保留空白、括号、函数名大小写、未变动引用及不可偏移项，支持默认越界 `#REF!` 坍缩（`overflow: 'ref'`）与对齐 Excel XML 共享公式加载的网格取模回绕（`overflow: 'wrap'`）。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（纯 ESM，纯 TypeScript/JavaScript，零运行时依赖）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/formula
```

## 快速开始

```ts
import {
    parseFormula,
    shiftFormula,
    tokenizeFormula,
} from '@ooxml-inspector/formula';

// OOXML 存储的公式不含前导 "="
const source = "SUM('Q1''s Data'!$A$1:B2, [1]!Sales[[#This Row],[Unit Price]])";

// 无损不变量：拼接全部 token.raw 严格等于原公式文本
const tokens = tokenizeFormula(source);
console.log(tokens.map((token) => token.raw).join('') === source); // true

// 只读 AST 解析
const ast = parseFormula(source);
console.log(ast.type); // 'CallExpr'

// 无损偏移相对引用（默认 overflow: 'ref'，对齐 Excel 复制公式）
console.log(shiftFormula(source, 3, 1));
// "SUM('Q1''s Data'!$A$1:C5, [1]!Sales[[#This Row],[Unit Price]])"

// 越界坍缩对齐 Excel #REF! 规则
console.log(shiftFormula('SUM(Sheet2!A1:B2)', -1, 0));
// "SUM(Sheet2!#REF!)"

// 网格取模回绕对齐 Excel XML <f t="shared"/> 加载行为
console.log(shiftFormula('SUM(A1048575:A1048576)', 1, 0, { overflow: 'wrap' }));
// "SUM(A1048576:A1)"
```

## 公开 API

- `tokenizeFormula(source)`：单遍无损词法扫描器，返回带首尾连续 UTF-16 `TextRange`（`[start, end)`）的 `readonly FormulaToken[]`。
- `parseFormula(source, options?)`：将不含前导 `=` 的 A1 公式解析为只读 `FormulaExpr` AST，支持配置 `maxRow`（默认 `1048576`）、`maxCol`（默认 `16384`）与 `maxDepth`（默认 `256`）。
- `shiftFormula(source, rowOffset, colOffset, options?)`：按安全整数 `(rowOffset, colOffset)` 无损偏移相对引用；默认按 Excel 复制公式语义坍缩越界为 `#REF!`（`overflow: 'ref'`），同时支持 `overflow: 'wrap'` 按网格取模回绕以对齐 Excel 加载 XML 共享公式的行为，支持传入 `ShiftFormulaOptions`。
- 词法与前缀类型：`FormulaToken`、`FormulaTokenType`、`SheetPrefix`、`StructuredRefItem`、`StructuredRefSpec`。
- AST 与配置类型：`FormulaExpr`、`ArrayItemExpr`、`NumberLiteral`、`StringLiteral`、`BooleanLiteral`、`ErrorLiteral`、`BinaryOperator`、`UnaryOperator`、`PostfixOperator`、`ParseFormulaOptions`、`ShiftFormulaOptions`、`ShiftOverflowMode`。
- 错误与位置类型：`FormulaError`、`FormulaErrorCode`、`TextRange`。

## 许可

MIT
