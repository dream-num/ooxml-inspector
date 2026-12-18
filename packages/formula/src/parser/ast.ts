import type { SheetPrefix } from '../lexer/sheet-prefix.js';
import type { StructuredRefSpec } from '../lexer/structured-ref.js';
import type { TextRange } from '../primitives/errors.js';

/**
 * 二元运算符集合（含范围 `:`、交集 `' '`、联合 `,`、算术、文本拼接与比较）。
 * @public
 */
export type BinaryOperator =
    | ':'
    | ' '
    | ','
    | '^'
    | '*'
    | '/'
    | '+'
    | '-'
    | '&'
    | '='
    | '<>'
    | '<'
    | '<='
    | '>'
    | '>=';

/**
 * 一元前缀运算符集合（算术 `+` / `-` 与隐式交集 `@`）。
 * @public
 */
export type UnaryOperator = '+' | '-' | '@';

/**
 * 后缀运算符集合（百分号 `%` 与动态数组溢出 `#`）。
 * @public
 */
export type PostfixOperator = '%' | '#';

/** @public */
export interface NumberLiteral {
    readonly type: 'NumberLiteral';
    /** IEEE 754 双精度数值；超范围字面量（如 `1e309`）按 `Number(raw)` 保留 `Infinity`，原文见 `raw`。 */
    readonly value: number;
    readonly raw: string;
    readonly range: TextRange;
}

/** @public */
export interface StringLiteral {
    readonly type: 'StringLiteral';
    readonly value: string;
    readonly raw: string;
    readonly range: TextRange;
}

/** @public */
export interface BooleanLiteral {
    readonly type: 'BooleanLiteral';
    readonly value: boolean;
    readonly raw: string;
    readonly range: TextRange;
}

/** @public */
export interface ErrorLiteral {
    readonly type: 'ErrorLiteral';
    readonly value: string;
    readonly range: TextRange;
}

/**
 * 数组常量内允许的元素节点（ECMA-376 §18.17.2.1）。
 * @public
 */
export type ArrayItemExpr =
    | NumberLiteral
    | StringLiteral
    | BooleanLiteral
    | ErrorLiteral
    | {
          readonly type: 'UnaryExpr';
          readonly op: '+' | '-';
          readonly operand: NumberLiteral;
          readonly range: TextRange;
      };

export interface ArrayLiteral {
    readonly type: 'ArrayLiteral';
    readonly rows: readonly (readonly ArrayItemExpr[])[];
    readonly range: TextRange;
}

export interface CellRef {
    readonly type: 'CellRef';
    readonly col: number;
    readonly row: number;
    readonly colAbs: boolean;
    readonly rowAbs: boolean;
    readonly raw: string;
    readonly range: TextRange;
}

export interface RowRef {
    readonly type: 'RowRef';
    readonly row: number;
    readonly abs: boolean;
    readonly raw: string;
    readonly range: TextRange;
}

export interface ColRef {
    readonly type: 'ColRef';
    readonly col: number;
    readonly abs: boolean;
    readonly raw: string;
    readonly range: TextRange;
}

export interface NameRef {
    readonly type: 'NameRef';
    readonly name: string;
    readonly range: TextRange;
}

export interface StructuredRef {
    readonly type: 'StructuredRef';
    readonly spec: StructuredRefSpec;
    readonly raw: string;
    readonly range: TextRange;
}

export interface ScopedRef {
    readonly type: 'ScopedRef';
    readonly prefix: SheetPrefix;
    readonly prefixRange: TextRange;
    readonly target: FormulaExpr;
    readonly range: TextRange;
}

export interface UnaryExpr {
    readonly type: 'UnaryExpr';
    readonly op: UnaryOperator;
    readonly operand: FormulaExpr;
    readonly range: TextRange;
}

export interface PostfixExpr {
    readonly type: 'PostfixExpr';
    readonly op: PostfixOperator;
    readonly operand: FormulaExpr;
    readonly range: TextRange;
}

export interface BinaryExpr {
    readonly type: 'BinaryExpr';
    readonly op: BinaryOperator;
    readonly left: FormulaExpr;
    readonly right: FormulaExpr;
    readonly range: TextRange;
}

export interface CallExpr {
    readonly type: 'CallExpr';
    readonly callee: FormulaExpr;
    readonly args: readonly FormulaExpr[];
    readonly range: TextRange;
}

export interface MissingArg {
    readonly type: 'MissingArg';
    readonly range: TextRange;
}

export interface GroupExpr {
    readonly type: 'GroupExpr';
    readonly expr: FormulaExpr;
    readonly range: TextRange;
}

/**
 * 只读公式抽象语法树节点（无循环父指针，全节点携带 `TextRange`）。
 * @public
 */
export type FormulaExpr =
    | NumberLiteral
    | StringLiteral
    | BooleanLiteral
    | ErrorLiteral
    | ArrayLiteral
    | CellRef
    | RowRef
    | ColRef
    | NameRef
    | StructuredRef
    | ScopedRef
    | UnaryExpr
    | PostfixExpr
    | BinaryExpr
    | CallExpr
    | MissingArg
    | GroupExpr;
