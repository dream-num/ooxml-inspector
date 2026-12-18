# @ooxml-inspector/formula

[English](./README.md) | 中文

纯 TypeScript、零运行时依赖的 SpreadsheetML 公式词法扫描器、只读 AST 解析器、无损引用偏移与静态分析基础包。

`@ooxml-inspector/formula` 对齐 ECMA-376 Part 1 §18.17 与 `[MS-XLSX]` §2.2.2（运算符优先级、结构化引用 XML 规则与引用偏移越界行为均结合真实 Excel 实测校准），提供四项核心能力：
- **无损 A1 词法扫描（`tokenizeFormula`）**：单遍扫描保留全部空白与首尾连续 UTF-16 `TextRange`，并在词法阶段校验工作表 / 3D / 外部工作簿前缀与表格结构化引用。
- **只读 AST 解析（`parseFormula`）**：递归下降 + Pratt 优先级解析，产出可安全 `JSON.stringify` 的无循环父指针 AST（`FormulaExpr`；注：超范围数字字面量如 `1e309` 的 `value` 为 `Infinity`，JSON 序列化会转为 `null`，原文仍完整保存在 `raw`），支持空白交集与 `LOG10(...)`/单元格消歧、网格上限与矩形数组常量校验，以及溢出 `#`、隐式交集 `@` 与高阶调用。
- **无损引用偏移（`shiftFormula`）**：基于 AST 语义定位与原串 Span Patching，仅替换坐标变动或越界退化的区间，原样保留空白、括号、函数名大小写及不可偏移项，越界 `#REF!` 坍缩规则与真实 Excel 对齐。
- **静态分析与遍历（`extractStaticRange`、`collectReferences`、`walkFormula`）**：基于迭代显式栈实现，支持规范化静态区域识别、按源码顺序收集引用以及无爆栈风险的前序 AST 遍历。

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
    collectReferences,
    extractStaticRange,
    parseFormula,
    shiftFormula,
    tokenizeFormula,
    walkFormula,
} from '@ooxml-inspector/formula';

// OOXML 存储的公式不含前导 "="
const source = "SUM('Q1''s Data'!$A$1:B2, [1]!Sales[[#This Row],[Unit Price]])";

// 无损不变量：拼接全部 token.raw 严格等于原公式文本
const tokens = tokenizeFormula(source);
console.log(tokens.map((token) => token.raw).join('') === source); // true

// 只读 AST 解析与引用收集
const ast = parseFormula(source);
console.log(ast.type); // 'CallExpr'
console.log(collectReferences(ast).length); // 2

// 无损偏移相对引用（如共享公式展开）
console.log(shiftFormula(source, 3, 1));
// "SUM('Q1''s Data'!$A$1:C5, [1]!Sales[[#This Row],[Unit Price]])"

// 静态区域规范化与前序遍历
console.log(extractStaticRange(parseFormula('Sheet2!C4:A2')));
// { prefix: { workbook: undefined, sheet: 'Sheet2', endSheet: undefined, quoted: false }, startRow: 2, endRow: 4, startCol: 1, endCol: 3, range: { start: 0, end: 12 } }

let nodes = 0;
walkFormula(ast, () => {
    nodes += 1;
});
console.log(nodes); // 8
```

## 公开 API

- `tokenizeFormula(source)`：单遍无损词法扫描器，返回带首尾连续 UTF-16 `TextRange`（`[start, end)`）的 `readonly FormulaToken[]`。
- `parseFormula(source, options?)`：将不含前导 `=` 的 A1 公式解析为只读 `FormulaExpr` AST，支持配置 `maxRow`（默认 `1048576`）、`maxCol`（默认 `16384`）与 `maxDepth`（默认 `256`）。
- `shiftFormula(source, rowOffset, colOffset, options?)`：按安全整数 `(rowOffset, colOffset)` 无损偏移相对引用；越界按 Excel 规则坍缩为 `#REF!` 并保留表/3D 前缀与未改写原文。
- `extractStaticRange(node)`：若节点为静态单格、矩形区域、整行或整列引用（含可选 `ScopedRef`），返回按 `min/max` 规范化的 `StaticRange`，否则返回 `undefined`。
- `collectReferences(node)`：按源码顺序收集静态区域、定义名称与结构化引用，返回 `readonly FormulaReference[]`（跳过 `SUM` 等常规无前缀函数名）。
- `walkFormula(node, visitor)`：前序遍历 AST 全部节点（迭代栈实现，对超长平铺链式公式无爆栈风险）。
- 类型与错误：`FormulaToken`、`FormulaTokenType`、`SheetPrefix`、`StructuredRefItem`、`StructuredRefSpec`、`FormulaExpr`、`ArrayItemExpr`、`NumberLiteral`、`StringLiteral`、`BooleanLiteral`、`ErrorLiteral`、`BinaryOperator`、`UnaryOperator`、`PostfixOperator`、`ParseFormulaOptions`、`ShiftFormulaOptions`、`StaticRange`、`FormulaReference`、`FormulaError`、`FormulaErrorCode`、`TextRange`。

## 许可

MIT
