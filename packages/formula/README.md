# @ooxml-inspector/formula

English | [中文](./README.zh-CN.md)

Zero-dependency SpreadsheetML formula tokenizer, read-only AST parser, lossless reference shifter, and static analyzer in pure TypeScript.

`@ooxml-inspector/formula` aligns with ECMA-376 Part 1 §18.17 and `[MS-XLSX]` §2.2.2 (with operator precedence, structured-reference XML rules, and shift out-of-bounds semantics verified against Excel), providing:
- **Lossless A1 lexer (`tokenizeFormula`)**: Single-pass tokenization preserving whitespace and contiguous UTF-16 `TextRange` spans, with up-front validation of sheet / 3D / external workbook prefixes and table structured references.
- **Read-only AST parser (`parseFormula`)**: Recursive-descent + Pratt parser producing parent-free AST nodes (`FormulaExpr`) safe for `JSON.stringify` (note: out-of-range numeric literals such as `1e309` store `Infinity` in `value`, which serializes as `null` in JSON while preserving the original text in `raw`), with context disambiguation (space intersection vs whitespace, `LOG10(...)` vs `LOG10`, grid bounds, rectangular array constants, `#` spill, `@` implicit intersection, and higher-order calls).
- **Lossless reference shifter (`shiftFormula`)**: AST-guided span patching that shifts relative A1 cell, row, and column references while preserving untouched whitespace, parentheses, casing, and non-shiftable items verbatim, matching Excel `#REF!` collapse rules on out-of-bounds shifts.
- **Static reference analysis (`extractStaticRange`, `collectReferences`, `walkFormula`)**: Iterative, stack-safe helpers for normalized rectangular range extraction, source-ordered reference collection, and preorder AST traversal.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, zero runtime dependencies).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/formula
```

## Quick Start

```ts
import {
    collectReferences,
    extractStaticRange,
    parseFormula,
    shiftFormula,
    tokenizeFormula,
    walkFormula,
} from '@ooxml-inspector/formula';

// OOXML formulas do not include a leading "="
const source = "SUM('Q1''s Data'!$A$1:B2, [1]!Sales[[#This Row],[Unit Price]])";

// Lossless lexing: concatenating all token.raw values equals the original input
const tokens = tokenizeFormula(source);
console.log(tokens.map((token) => token.raw).join('') === source); // true

// Read-only AST parsing & reference extraction
const ast = parseFormula(source);
console.log(ast.type); // 'CallExpr'
console.log(collectReferences(ast).length); // 2

// Lossless relative reference shifting (e.g. shared-formula expansion)
console.log(shiftFormula(source, 3, 1));
// "SUM('Q1''s Data'!$A$1:C5, [1]!Sales[[#This Row],[Unit Price]])"

// Static range normalization & preorder AST traversal
console.log(extractStaticRange(parseFormula('Sheet2!C4:A2')));
// { prefix: { workbook: undefined, sheet: 'Sheet2', endSheet: undefined, quoted: false }, startRow: 2, endRow: 4, startCol: 1, endCol: 3, range: { start: 0, end: 12 } }

let nodes = 0;
walkFormula(ast, () => {
    nodes += 1;
});
console.log(nodes); // 8
```

## Public API

- `tokenizeFormula(source)`: Single-pass lossless lexer returning `readonly FormulaToken[]` with contiguous UTF-16 `TextRange` spans (`[start, end)`).
- `parseFormula(source, options?)`: Parses an A1 formula (without leading `=`) into a read-only `FormulaExpr` AST. Supports configurable `maxRow` (default `1048576`), `maxCol` (default `16384`), and `maxDepth` (default `256`).
- `shiftFormula(source, rowOffset, colOffset, options?)`: Losslessly shifts relative references by safe integers `(rowOffset, colOffset)` via span patching; collapses out-of-bounds references to `#REF!` while preserving sheet/3D prefixes and untouched source text.
- `extractStaticRange(node)`: Returns a min/max-normalized `StaticRange` if `node` is a static cell, rectangle, row, or column reference (optionally wrapped in `ScopedRef`); otherwise returns `undefined`.
- `collectReferences(node)`: Collects all static ranges, defined-name references, and structured references in source order as `readonly FormulaReference[]` (skipping plain function callees such as `SUM`).
- `walkFormula(node, visitor)`: Iteratively visits every node in the AST in preorder without call-stack overflow risk on wide chains.
- Types & errors: `FormulaToken`, `FormulaTokenType`, `SheetPrefix`, `StructuredRefItem`, `StructuredRefSpec`, `FormulaExpr`, `ArrayItemExpr`, `NumberLiteral`, `StringLiteral`, `BooleanLiteral`, `ErrorLiteral`, `BinaryOperator`, `UnaryOperator`, `PostfixOperator`, `ParseFormulaOptions`, `ShiftFormulaOptions`, `StaticRange`, `FormulaReference`, `FormulaError`, `FormulaErrorCode`, `TextRange`.

## License

MIT
