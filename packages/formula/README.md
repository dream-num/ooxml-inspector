# @ooxml-inspector/formula

English | [中文](./README.zh-CN.md)

Zero-dependency SpreadsheetML formula tokenizer, read-only AST parser, and lossless reference shifter in pure TypeScript.

`@ooxml-inspector/formula` aligns with ECMA-376 Part 1 §18.17 and `[MS-XLSX]` §2.2.2 (with operator precedence, structured-reference XML rules, and shift out-of-bounds semantics verified against Excel), providing:
- **Lossless A1 lexer (`tokenizeFormula`)**: Single-pass tokenization preserving whitespace and contiguous UTF-16 `TextRange` spans, with up-front validation of sheet / 3D / external workbook prefixes and table structured references.
- **Read-only AST parser (`parseFormula`)**: Recursive-descent + Pratt parser producing JSON-serializable, parent-free AST nodes (`FormulaExpr`) with context disambiguation (space intersection vs whitespace, `LOG10(...)` vs `LOG10`, grid bounds, rectangular array constants, `#` spill, `@` implicit intersection, and higher-order calls).
- **Lossless reference shifter (`shiftFormula`)**: AST-guided span patching that shifts relative A1 cell, row, and column references while preserving untouched whitespace, parentheses, casing, unchanged references, and non-shiftable items verbatim, supporting both Excel `#REF!` collapse (`overflow: 'ref'`, default) and modulo grid wrap-around (`overflow: 'wrap'`) for XML shared-formula loading.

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
    parseFormula,
    shiftFormula,
    tokenizeFormula,
} from '@ooxml-inspector/formula';

// OOXML formulas do not include a leading "="
const source = "SUM('Q1''s Data'!$A$1:B2, [1]!Sales[[#This Row],[Unit Price]])";

// Lossless lexing: concatenating all token.raw values equals the original input
const tokens = tokenizeFormula(source);
console.log(tokens.map((token) => token.raw).join('') === source); // true

// Read-only AST parsing
const ast = parseFormula(source);
console.log(ast.type); // 'CallExpr'

// Lossless relative reference shifting (default overflow: 'ref', matching Excel formula copy)
console.log(shiftFormula(source, 3, 1));
// "SUM('Q1''s Data'!$A$1:C5, [1]!Sales[[#This Row],[Unit Price]])"

// Out-of-bounds collapse matches Excel #REF! rules
console.log(shiftFormula('SUM(Sheet2!A1:B2)', -1, 0));
// "SUM(Sheet2!#REF!)"

// Modulo grid wrap-around matches Excel XML <f t="shared"/> loading
console.log(shiftFormula('SUM(A1048575:A1048576)', 1, 0, { overflow: 'wrap' }));
// "SUM(A1048576:A1)"
```

## Public API

- `tokenizeFormula(source)`: Single-pass lossless lexer returning `readonly FormulaToken[]` with contiguous UTF-16 `TextRange` spans (`[start, end)`).
- `parseFormula(source, options?)`: Parses an A1 formula (without leading `=`) into a read-only `FormulaExpr` AST. Supports configurable `maxRow` (default `1048576`), `maxCol` (default `16384`), and `maxDepth` (default `256`).
- `shiftFormula(source, rowOffset, colOffset, options?)`: Losslessly shifts relative references by safe integers `(rowOffset, colOffset)` via span patching; defaults to collapsing out-of-bounds references to `#REF!` (`overflow: 'ref'`) and supports modulo grid wrap-around (`overflow: 'wrap'`) matching Excel XML shared-formula loading. Accepts `ShiftFormulaOptions`.
- Lexical & prefix types: `FormulaToken`, `FormulaTokenType`, `SheetPrefix`, `StructuredRefItem`, `StructuredRefSpec`.
- AST & option types: `FormulaExpr`, `ArrayItemExpr`, `NumberLiteral`, `StringLiteral`, `BooleanLiteral`, `ErrorLiteral`, `BinaryOperator`, `UnaryOperator`, `PostfixOperator`, `ParseFormulaOptions`, `ShiftFormulaOptions`, `ShiftOverflowMode`.
- Error & range types: `FormulaError`, `FormulaErrorCode`, `TextRange`.

## License

MIT
