import { parseSheetPrefix, parseStructuredRef, tokenizeFormula } from '../lexer/index.js';
import type { FormulaToken } from '../lexer/index.js';
import {
    BP,
    DEFAULT_MAX_COL,
    DEFAULT_MAX_DEPTH,
    DEFAULT_MAX_ROW,
    FormulaError,
    parseCellAtom,
    parseColAtom,
    parseRowAtom,
} from '../primitives/index.js';
import type { TextRange } from '../primitives/index.js';
import type {
    ArrayItemExpr,
    ArrayLiteral,
    BinaryExpr,
    BinaryOperator,
    BooleanLiteral,
    CallExpr,
    CellRef,
    ColRef,
    ErrorLiteral,
    FormulaExpr,
    GroupExpr,
    MissingArg,
    NameRef,
    NumberLiteral,
    PostfixExpr,
    RowRef,
    ScopedRef,
    StringLiteral,
    StructuredRef,
    UnaryExpr,
    UnaryOperator,
} from './ast.js';

/**
 * `parseFormula` 可选配置项。
 * @public
 */
export interface ParseFormulaOptions {
    /** 网格最大行数（默认 `1048576`）。 */
    readonly maxRow?: number;
    /** 网格最大列数（默认 `16384`，即 `XFD`）。 */
    readonly maxCol?: number;
    /** 最大递归嵌套深度（默认 `256`）。 */
    readonly maxDepth?: number;
}

function validatePositiveInt(value: number, name: string): number {
    if (!Number.isSafeInteger(value) || value < 1) {
        throw new RangeError(`${name} must be a positive safe integer, got ${value}`);
    }
    return value;
}

function decodeStringLiteral(raw: string): string {
    return raw.slice(1, -1).replace(/""/g, '"');
}

function isBooleanIdent(raw: string): boolean {
    const upper = raw.toUpperCase();
    return upper === 'TRUE' || upper === 'FALSE';
}

function isReferenceExpr(node: FormulaExpr): boolean {
    switch (node.type) {
        case 'CellRef':
        case 'RowRef':
        case 'ColRef':
        case 'NameRef':
        case 'ScopedRef':
        case 'StructuredRef':
        case 'CallExpr':
        case 'GroupExpr':
            return true;
        case 'BinaryExpr':
            return node.op === ':' || node.op === ' ' || node.op === ',';
        case 'UnaryExpr':
            return node.op === '@';
        case 'PostfixExpr':
            return node.op === '#';
        default:
            return false;
    }
}

function isCallableExpr(node: FormulaExpr): boolean {
    if (node.type === 'NameRef' || node.type === 'CallExpr' || node.type === 'GroupExpr') {
        return true;
    }
    return node.type === 'ScopedRef' && node.target.type === 'NameRef';
}

function isRowRangeExpr(node: FormulaExpr): boolean {
    const inner = node.type === 'ScopedRef' ? node.target : node;
    return inner.type === 'BinaryExpr' && inner.op === ':' && inner.right.type === 'RowRef';
}

function isColRangeExpr(node: FormulaExpr): boolean {
    const inner = node.type === 'ScopedRef' ? node.target : node;
    return inner.type === 'BinaryExpr' && inner.op === ':' && inner.right.type === 'ColRef';
}

function getBinaryPrecedence(
    tok: FormulaToken,
    allowUnion: boolean,
): { readonly op: BinaryOperator; readonly bp: number } | undefined {
    if (tok.type === 'comma') {
        return allowUnion ? { op: ',', bp: BP.UNION } : undefined;
    }
    if (tok.type !== 'operator') {
        return undefined;
    }
    switch (tok.raw) {
        case '=':
        case '<>':
        case '<':
        case '<=':
        case '>':
        case '>=':
            return { op: tok.raw, bp: BP.COMPARE };
        case '&':
            return { op: '&', bp: BP.CONCAT };
        case '+':
        case '-':
            return { op: tok.raw, bp: BP.ADD };
        case '*':
        case '/':
            return { op: tok.raw, bp: BP.MUL };
        case '^':
            return { op: '^', bp: BP.POWER };
        case ':':
            return { op: ':', bp: BP.RANGE };
        default:
            return undefined;
    }
}

class FormulaParser {
    private readonly tokens: readonly FormulaToken[];
    private readonly sourceLen: number;
    private readonly maxRow: number;
    private readonly maxCol: number;
    private readonly maxDepth: number;
    private pos = 0;
    private depth = 0;

    constructor(
        tokens: readonly FormulaToken[],
        sourceLen: number,
        maxRow: number,
        maxCol: number,
        maxDepth: number,
    ) {
        this.tokens = tokens;
        this.sourceLen = sourceLen;
        this.maxRow = maxRow;
        this.maxCol = maxCol;
        this.maxDepth = maxDepth;
    }

    parseRoot(): FormulaExpr {
        this.skipWhitespace();
        if (this.pos >= this.tokens.length) {
            throw new FormulaError('EMPTY_FORMULA', 'Formula cannot be empty', {
                start: 0,
                end: this.sourceLen,
            });
        }
        const expr = this.parseExpr(BP.NONE, true);
        this.skipWhitespace();
        const trailing = this.tokens[this.pos];
        if (trailing !== undefined) {
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                `Unexpected trailing token "${trailing.raw}"`,
                trailing.range,
            );
        }
        return expr;
    }

    private eofRange(): TextRange {
        return { start: this.sourceLen, end: this.sourceLen };
    }

    private skipWhitespace(): void {
        while (this.pos < this.tokens.length && this.tokens[this.pos]?.type === 'whitespace') {
            this.pos += 1;
        }
    }

    private peekNonWsIndex(from = this.pos): number {
        let i = from;
        while (i < this.tokens.length && this.tokens[i]?.type === 'whitespace') {
            i += 1;
        }
        return i;
    }

    private isTightLParenAfter(index: number): boolean {
        return this.tokens[index + 1]?.type === 'lparen';
    }

    private hasSpillAfter(index: number): boolean {
        const afterTok = this.tokens[this.peekNonWsIndex(index + 1)];
        return afterTok?.type === 'operator' && afterTok.raw === '#';
    }

    private canStartReferenceAt(index: number): boolean {
        const tok = this.tokens[index];
        if (tok === undefined) {
            return false;
        }
        switch (tok.type) {
            case 'dollarAtom':
            case 'sheetPrefix':
            case 'structuredRef':
            case 'lparen':
                return true;
            case 'ident':
                if (this.isTightLParenAfter(index)) {
                    return true;
                }
                return !isBooleanIdent(tok.raw);
            case 'operator':
                return tok.raw === '@';
            case 'number': {
                const afterIdx = this.peekNonWsIndex(index + 1);
                const afterTok = this.tokens[afterIdx];
                return afterTok?.type === 'operator' && afterTok.raw === ':';
            }
            default:
                return false;
        }
    }

    private parseExpr(minBp: number, allowUnion: boolean): FormulaExpr {
        this.depth += 1;
        if (this.depth > this.maxDepth) {
            const tok = this.tokens[this.peekNonWsIndex()];
            throw new FormulaError(
                'MAX_DEPTH_EXCEEDED',
                `Formula nesting depth exceeded limit of ${this.maxDepth}`,
                tok?.range ?? this.eofRange(),
            );
        }

        try {
            let left = this.parsePrefixOrPrimary(allowUnion);

            while (this.pos < this.tokens.length) {
                const rawNext = this.tokens[this.pos];
                if (rawNext === undefined) {
                    break;
                }

                // 1. 紧邻无空白 `(...)` 后缀调用（优先级 12）
                if (rawNext.type === 'lparen') {
                    if (BP.POSTFIX_CALL_SPILL < minBp || !isCallableExpr(left)) {
                        break;
                    }
                    left = this.parseCallSuffix(left);
                    continue;
                }

                // 2. 空白交集判定（优先级 10）
                if (rawNext.type === 'whitespace') {
                    const nextIdx = this.peekNonWsIndex(this.pos);
                    if (
                        BP.INTERSECT >= minBp &&
                        isReferenceExpr(left) &&
                        this.canStartReferenceAt(nextIdx)
                    ) {
                        this.pos = nextIdx;
                        const right = this.parseExpr(BP.INTERSECT + 1, allowUnion);
                        left = {
                            type: 'BinaryExpr',
                            op: ' ',
                            left,
                            right,
                            range: { start: left.range.start, end: right.range.end },
                        };
                        continue;
                    }
                    // 非交集空白：先探测后继非空白 token 是否属于可继续结合的运算符
                    if (nextIdx >= this.tokens.length) {
                        break;
                    }
                    const nextSig = this.tokens[nextIdx];
                    if (nextSig === undefined) {
                        break;
                    }
                    const nextPostfixBp =
                        nextSig.type === 'operator' && nextSig.raw === '#'
                            ? BP.POSTFIX_CALL_SPILL
                            : nextSig.type === 'operator' && nextSig.raw === '%'
                              ? BP.PERCENT
                              : undefined;
                    if (nextPostfixBp !== undefined) {
                        if (nextPostfixBp < minBp) {
                            break;
                        }
                        this.pos = nextIdx;
                        continue;
                    }
                    const nextBin = getBinaryPrecedence(nextSig, allowUnion);
                    if (nextBin === undefined || nextBin.bp < minBp) {
                        break;
                    }
                    this.pos = nextIdx;
                    continue;
                }

                // 3. 后缀 `#` 与 `%`
                if (rawNext.type === 'operator' && rawNext.raw === '#') {
                    if (BP.POSTFIX_CALL_SPILL < minBp) {
                        break;
                    }
                    this.pos += 1;
                    const postfix: PostfixExpr = {
                        type: 'PostfixExpr',
                        op: '#',
                        operand: left,
                        range: { start: left.range.start, end: rawNext.range.end },
                    };
                    left = postfix;
                    continue;
                }
                if (rawNext.type === 'operator' && rawNext.raw === '%') {
                    if (BP.PERCENT < minBp) {
                        break;
                    }
                    this.pos += 1;
                    const postfix: PostfixExpr = {
                        type: 'PostfixExpr',
                        op: '%',
                        operand: left,
                        range: { start: left.range.start, end: rawNext.range.end },
                    };
                    left = postfix;
                    continue;
                }

                // 4. 二元运算符（含 `:`、`,`、算术、拼接、比较）
                const bin = getBinaryPrecedence(rawNext, allowUnion);
                if (bin === undefined || bin.bp < minBp) {
                    break;
                }
                this.pos += 1; // 消费运算符
                const right =
                    bin.op === ':'
                        ? this.parseRangeRightOperand(left, rawNext, allowUnion)
                        : this.parseExpr(bin.bp + 1, allowUnion);

                const binary: BinaryExpr = {
                    type: 'BinaryExpr',
                    op: bin.op,
                    left,
                    right,
                    range: { start: left.range.start, end: right.range.end },
                };
                left = binary;
            }

            return left;
        } finally {
            this.depth -= 1;
        }
    }

    private parseRangeRightOperand(
        left: FormulaExpr,
        colonTok: FormulaToken,
        allowUnion: boolean,
    ): FormulaExpr {
        if (left.type === 'NumberLiteral') {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Invalid left operand "${left.raw}" for ":" range operator`,
                left.range,
            );
        }

        const nextIdx = this.peekNonWsIndex();
        const nextTok = this.tokens[nextIdx];
        if (nextTok === undefined) {
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                'Expected right operand after ":"',
                colonTok.range,
            );
        }

        // 链式整行范围 `1:3:5` / `1:3:$5` / `Sheet2!1:3:$5`
        if (isRowRangeExpr(left) && (nextTok.type === 'number' || nextTok.type === 'dollarAtom')) {
            const parsedRow = parseRowAtom(nextTok.raw, this.maxRow);
            if (parsedRow !== undefined) {
                if (this.hasSpillAfter(nextIdx)) {
                    throw new FormulaError(
                        'INVALID_REFERENCE',
                        `Row reference "${nextTok.raw}" cannot be followed by "#" spill operator`,
                        nextTok.range,
                    );
                }
                this.pos = nextIdx + 1;
                const rowRef: RowRef = {
                    type: 'RowRef',
                    row: parsedRow.row,
                    abs: parsedRow.abs,
                    raw: nextTok.raw,
                    range: nextTok.range,
                };
                return rowRef;
            }
        }

        // 链式整列范围 `A:B:C` / `A:B:$C` / `Sheet2!A:B:C`（右端紧跟 `#` 时不提升为 ColRef）
        if (
            isColRangeExpr(left) &&
            !this.hasSpillAfter(nextIdx) &&
            ((nextTok.type === 'ident' && !this.isTightLParenAfter(nextIdx)) ||
                nextTok.type === 'dollarAtom')
        ) {
            const parsedCol = parseColAtom(nextTok.raw, this.maxCol);
            if (parsedCol !== undefined) {
                this.pos = nextIdx + 1;
                const colRef: ColRef = {
                    type: 'ColRef',
                    col: parsedCol.col,
                    abs: parsedCol.abs,
                    raw: nextTok.raw,
                    range: nextTok.range,
                };
                return colRef;
            }
        }

        const right = this.parseExpr(BP.RANGE + 1, allowUnion);
        if (right.type === 'NumberLiteral') {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Invalid right operand "${right.raw}" for ":" range operator`,
                right.range,
            );
        }
        return right;
    }

    private parsePrefixOrPrimary(allowUnion: boolean): FormulaExpr {
        this.skipWhitespace();
        const tok = this.tokens[this.pos];
        if (tok === undefined) {
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                'Unexpected end of formula',
                this.eofRange(),
            );
        }

        // 一元前缀运算符：`+`、`-`、`@`
        if (tok.type === 'operator' && (tok.raw === '+' || tok.raw === '-' || tok.raw === '@')) {
            const op: UnaryOperator = tok.raw;
            const rbp = op === '@' ? BP.IMPLICIT_INTERSECT : BP.UNARY;
            this.pos += 1;
            const operand = this.parseExpr(rbp, allowUnion);
            const unary: UnaryExpr = {
                type: 'UnaryExpr',
                op,
                operand,
                range: { start: tok.range.start, end: operand.range.end },
            };
            return unary;
        }

        return this.parsePrimary();
    }

    private parsePrimary(): FormulaExpr {
        this.skipWhitespace();
        const tokIdx = this.pos;
        const tok = this.tokens[tokIdx];
        if (tok === undefined) {
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                'Unexpected end of formula',
                this.eofRange(),
            );
        }

        switch (tok.type) {
            case 'number':
                return this.parseNumberOrRowRange(tokIdx, tok);
            case 'string': {
                this.pos += 1;
                const lit: StringLiteral = {
                    type: 'StringLiteral',
                    value: decodeStringLiteral(tok.raw),
                    raw: tok.raw,
                    range: tok.range,
                };
                return lit;
            }
            case 'error': {
                this.pos += 1;
                const lit: ErrorLiteral = {
                    type: 'ErrorLiteral',
                    value: tok.raw,
                    range: tok.range,
                };
                return lit;
            }
            case 'lbrace':
                return this.parseArrayLiteral();
            case 'lparen':
                return this.parseGroupExpr();
            case 'sheetPrefix':
                return this.parseScopedRef();
            case 'structuredRef': {
                this.pos += 1;
                const spec = parseStructuredRef(tok.raw, tok.range.start);
                const node: StructuredRef = {
                    type: 'StructuredRef',
                    spec,
                    raw: tok.raw,
                    range: tok.range,
                };
                return node;
            }
            case 'dollarAtom':
                return this.parseDollarAtom(tok);
            case 'ident':
                return this.parseIdentOrRef(tokIdx, tok);
            default:
                throw new FormulaError(
                    'UNEXPECTED_TOKEN',
                    `Unexpected token "${tok.raw}"`,
                    tok.range,
                );
        }
    }

    private parseNumberOrRowRange(tokIdx: number, tok: FormulaToken): NumberLiteral | BinaryExpr {
        const afterIdx = this.peekNonWsIndex(tokIdx + 1);
        const afterTok = this.tokens[afterIdx];

        if (afterTok?.type === 'operator' && afterTok.raw === ':') {
            const row1 = parseRowAtom(tok.raw, this.maxRow);
            if (row1 === undefined) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Invalid row reference "${tok.raw}"`,
                    tok.range,
                );
            }
            const rightIdx = this.peekNonWsIndex(afterIdx + 1);
            const rightTok = this.tokens[rightIdx];
            if (rightTok === undefined) {
                throw new FormulaError(
                    'UNEXPECTED_TOKEN',
                    'Expected row reference after ":"',
                    afterTok.range,
                );
            }
            if (rightTok.type !== 'number' && rightTok.type !== 'dollarAtom') {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Expected row reference after ":", got "${rightTok.raw}"`,
                    rightTok.range,
                );
            }
            const row2 = parseRowAtom(rightTok.raw, this.maxRow);
            if (row2 === undefined) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Invalid row reference "${rightTok.raw}"`,
                    rightTok.range,
                );
            }
            if (this.hasSpillAfter(rightIdx)) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Row reference "${rightTok.raw}" cannot be followed by "#" spill operator`,
                    rightTok.range,
                );
            }
            this.pos = rightIdx + 1;
            const leftNode: RowRef = {
                type: 'RowRef',
                row: row1.row,
                abs: row1.abs,
                raw: tok.raw,
                range: tok.range,
            };
            const rightNode: RowRef = {
                type: 'RowRef',
                row: row2.row,
                abs: row2.abs,
                raw: rightTok.raw,
                range: rightTok.range,
            };
            return {
                type: 'BinaryExpr',
                op: ':',
                left: leftNode,
                right: rightNode,
                range: { start: tok.range.start, end: rightTok.range.end },
            };
        }

        this.pos += 1;
        return {
            type: 'NumberLiteral',
            value: Number(tok.raw),
            raw: tok.raw,
            range: tok.range,
        };
    }

    private parseDollarAtom(tok: FormulaToken): CellRef | BinaryExpr {
        const cell = parseCellAtom(tok.raw, this.maxRow, this.maxCol);
        if (cell !== undefined) {
            this.pos += 1;
            return {
                type: 'CellRef',
                col: cell.col,
                row: cell.row,
                colAbs: cell.colAbs,
                rowAbs: cell.rowAbs,
                raw: tok.raw,
                range: tok.range,
            };
        }

        const row1 = parseRowAtom(tok.raw, this.maxRow);
        if (row1 !== undefined) {
            const afterIdx = this.peekNonWsIndex(this.pos + 1);
            const afterTok = this.tokens[afterIdx];
            if (afterTok?.type !== 'operator' || afterTok.raw !== ':') {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Standalone row reference "${tok.raw}" must be part of a row range`,
                    tok.range,
                );
            }
            const rightIdx = this.peekNonWsIndex(afterIdx + 1);
            const rightTok = this.tokens[rightIdx];
            if (rightTok === undefined) {
                throw new FormulaError(
                    'UNEXPECTED_TOKEN',
                    'Expected row reference after ":"',
                    afterTok.range,
                );
            }
            if (rightTok.type !== 'number' && rightTok.type !== 'dollarAtom') {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Expected row reference after ":", got "${rightTok.raw}"`,
                    rightTok.range,
                );
            }
            const row2 = parseRowAtom(rightTok.raw, this.maxRow);
            if (row2 === undefined) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Invalid row reference "${rightTok.raw}"`,
                    rightTok.range,
                );
            }
            if (this.hasSpillAfter(rightIdx)) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Row reference "${rightTok.raw}" cannot be followed by "#" spill operator`,
                    rightTok.range,
                );
            }
            this.pos = rightIdx + 1;
            return {
                type: 'BinaryExpr',
                op: ':',
                left: {
                    type: 'RowRef',
                    row: row1.row,
                    abs: row1.abs,
                    raw: tok.raw,
                    range: tok.range,
                },
                right: {
                    type: 'RowRef',
                    row: row2.row,
                    abs: row2.abs,
                    raw: rightTok.raw,
                    range: rightTok.range,
                },
                range: { start: tok.range.start, end: rightTok.range.end },
            };
        }

        const col1 = parseColAtom(tok.raw, this.maxCol);
        if (col1 !== undefined) {
            const afterIdx = this.peekNonWsIndex(this.pos + 1);
            const afterTok = this.tokens[afterIdx];
            if (afterTok?.type !== 'operator' || afterTok.raw !== ':') {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Standalone column reference "${tok.raw}" must be part of a column range`,
                    tok.range,
                );
            }
            const rightIdx = this.peekNonWsIndex(afterIdx + 1);
            const rightTok = this.tokens[rightIdx];
            if (rightTok === undefined) {
                throw new FormulaError(
                    'UNEXPECTED_TOKEN',
                    'Expected column reference after ":"',
                    afterTok.range,
                );
            }
            if (
                (rightTok.type !== 'ident' || this.isTightLParenAfter(rightIdx)) &&
                rightTok.type !== 'dollarAtom'
            ) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Expected column reference after ":", got "${rightTok.raw}"`,
                    rightTok.range,
                );
            }
            const col2 = parseColAtom(rightTok.raw, this.maxCol);
            if (col2 === undefined) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Invalid column reference "${rightTok.raw}"`,
                    rightTok.range,
                );
            }
            if (this.hasSpillAfter(rightIdx)) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Column reference "${rightTok.raw}" cannot be followed by "#" spill operator`,
                    rightTok.range,
                );
            }
            this.pos = rightIdx + 1;
            return {
                type: 'BinaryExpr',
                op: ':',
                left: {
                    type: 'ColRef',
                    col: col1.col,
                    abs: col1.abs,
                    raw: tok.raw,
                    range: tok.range,
                },
                right: {
                    type: 'ColRef',
                    col: col2.col,
                    abs: col2.abs,
                    raw: rightTok.raw,
                    range: rightTok.range,
                },
                range: { start: tok.range.start, end: rightTok.range.end },
            };
        }

        throw new FormulaError(
            'INVALID_REFERENCE',
            `Invalid cell, row, or column reference "${tok.raw}"`,
            tok.range,
        );
    }

    private parseIdentOrRef(
        tokIdx: number,
        tok: FormulaToken,
    ): BooleanLiteral | CellRef | NameRef | BinaryExpr {
        // 紧邻 `(` 时一律作为函数名 `NameRef`（含 `LOG10(...)`、`TRUE()`）
        if (this.isTightLParenAfter(tokIdx)) {
            this.pos += 1;
            return {
                type: 'NameRef',
                name: tok.raw,
                range: tok.range,
            };
        }

        const upper = tok.raw.toUpperCase();
        if (upper === 'TRUE' || upper === 'FALSE') {
            this.pos += 1;
            return {
                type: 'BooleanLiteral',
                value: upper === 'TRUE',
                raw: tok.raw,
                range: tok.range,
            };
        }

        const cell = parseCellAtom(tok.raw, this.maxRow, this.maxCol);
        if (cell !== undefined) {
            this.pos += 1;
            return {
                type: 'CellRef',
                col: cell.col,
                row: cell.row,
                colAbs: cell.colAbs,
                rowAbs: cell.rowAbs,
                raw: tok.raw,
                range: tok.range,
            };
        }

        // `A:C` / `A:$C` 整列范围提升（右端紧跟 `#` 溢出后缀时不提升为静态整列范围）
        const col1 = parseColAtom(tok.raw, this.maxCol);
        if (col1 !== undefined) {
            const afterIdx = this.peekNonWsIndex(tokIdx + 1);
            const afterTok = this.tokens[afterIdx];
            if (afterTok?.type === 'operator' && afterTok.raw === ':') {
                const rightIdx = this.peekNonWsIndex(afterIdx + 1);
                const rightTok = this.tokens[rightIdx];
                if (
                    rightTok !== undefined &&
                    !this.hasSpillAfter(rightIdx) &&
                    ((rightTok.type === 'ident' && !this.isTightLParenAfter(rightIdx)) ||
                        rightTok.type === 'dollarAtom')
                ) {
                    const col2 = parseColAtom(rightTok.raw, this.maxCol);
                    if (col2 !== undefined) {
                        this.pos = rightIdx + 1;
                        return {
                            type: 'BinaryExpr',
                            op: ':',
                            left: {
                                type: 'ColRef',
                                col: col1.col,
                                abs: col1.abs,
                                raw: tok.raw,
                                range: tok.range,
                            },
                            right: {
                                type: 'ColRef',
                                col: col2.col,
                                abs: col2.abs,
                                raw: rightTok.raw,
                                range: rightTok.range,
                            },
                            range: { start: tok.range.start, end: rightTok.range.end },
                        };
                    }
                }
            }
        }

        this.pos += 1;
        return {
            type: 'NameRef',
            name: tok.raw,
            range: tok.range,
        };
    }

    private parseScopedRef(): ScopedRef {
        const prefixTok = this.tokens[this.pos];
        if (prefixTok === undefined || prefixTok.type !== 'sheetPrefix') {
            throw new FormulaError('UNEXPECTED_TOKEN', 'Expected sheet prefix', this.eofRange());
        }
        const prefix = parseSheetPrefix(prefixTok.raw, prefixTok.range.start);
        this.pos += 1;

        // `Sheet1!A1` 前缀与目标间不允许空白
        const t1Idx = this.pos;
        const t1 = this.tokens[t1Idx];
        if (t1 === undefined) {
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                `Expected reference target after "${prefixTok.raw}"`,
                this.eofRange(),
            );
        }

        // 1. `Sheet2!#REF!` / `[1]!#REF!`
        if (t1.type === 'error') {
            if (t1.raw.toUpperCase() !== '#REF!') {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Unexpected error literal "${t1.raw}" after sheet prefix`,
                    t1.range,
                );
            }
            this.pos += 1;
            const target: ErrorLiteral = {
                type: 'ErrorLiteral',
                value: t1.raw,
                range: t1.range,
            };
            return {
                type: 'ScopedRef',
                prefix,
                prefixRange: prefixTok.range,
                target,
                range: { start: prefixTok.range.start, end: target.range.end },
            };
        }

        // 1.5 带 `!` 前缀的结构化引用：`[1]!Table1[Col]`、`'[1]'!Table1[Col]`、`[1]Sheet1!Table1[Col]`、
        //     `Sheet1!Table1[Col]` 及本地单表前缀表内省略表名 `Sheet1![Col]` / `Sheet1![#Headers]`
        //     （禁止 3D 前缀、内嵌工作簿前缀，以及外部工作簿前缀下省略表名）
        if (t1.type === 'structuredRef') {
            if (prefix.endSheet !== undefined) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `3D sheet prefix "${prefixTok.raw}" cannot precede a structured reference`,
                    prefixTok.range,
                );
            }
            const spec = parseStructuredRef(t1.raw, t1.range.start);
            if (spec.workbook !== undefined) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Structured reference "${t1.raw}" after "${prefixTok.raw}" cannot include an embedded workbook prefix`,
                    t1.range,
                );
            }
            if (prefix.workbook !== undefined && spec.table === undefined) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Structured reference "${t1.raw}" after external workbook prefix "${prefixTok.raw}" must specify a table name`,
                    t1.range,
                );
            }
            this.pos += 1;
            const target: StructuredRef = {
                type: 'StructuredRef',
                spec,
                raw: t1.raw,
                range: t1.range,
            };
            return {
                type: 'ScopedRef',
                prefix,
                prefixRange: prefixTok.range,
                target,
                range: { start: prefixTok.range.start, end: target.range.end },
            };
        }

        // `[1]!Name` 无工作表名时仅允许定义名称、显式表名结构化引用（已在上方处理）或 `#REF!`
        if (prefix.sheet === undefined) {
            if (t1.type !== 'ident' || isBooleanIdent(t1.raw)) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `External workbook prefix "${prefixTok.raw}" requires a defined name, structured reference, or "#REF!"`,
                    t1.range,
                );
            }
            if (
                !this.isTightLParenAfter(t1Idx) &&
                parseCellAtom(t1.raw, this.maxRow, this.maxCol) !== undefined
            ) {
                throw new FormulaError(
                    'INVALID_REFERENCE',
                    `Cell reference "${t1.raw}" requires a sheet name in "${prefixTok.raw}"`,
                    t1.range,
                );
            }
            this.pos += 1;
            const target: NameRef = {
                type: 'NameRef',
                name: t1.raw,
                range: t1.range,
            };
            return {
                type: 'ScopedRef',
                prefix,
                prefixRange: prefixTok.range,
                target,
                range: { start: prefixTok.range.start, end: target.range.end },
            };
        }

        // 2. `Sheet2!1:3` / `Sheet2!1:$3`
        if (t1.type === 'number') {
            const target = this.parseScopedRowRange(t1Idx, t1);
            return {
                type: 'ScopedRef',
                prefix,
                prefixRange: prefixTok.range,
                target,
                range: { start: prefixTok.range.start, end: target.range.end },
            };
        }

        // 3. `Sheet2!$A$1` / `Sheet2!$A$1:$B$2` / `Sheet2!$1:$3` / `Sheet2!$A:$C`
        if (t1.type === 'dollarAtom') {
            const target = this.parseScopedDollarTarget(t1Idx, t1);
            return {
                type: 'ScopedRef',
                prefix,
                prefixRange: prefixTok.range,
                target,
                range: { start: prefixTok.range.start, end: target.range.end },
            };
        }

        // 4. `Sheet2!A1` / `Sheet2!A1:B2` / `Sheet2!A:C` / `Sheet2!Name` / `Sheet2!Func(...)`
        if (t1.type === 'ident') {
            const target = this.parseScopedIdentTarget(t1Idx, t1);
            return {
                type: 'ScopedRef',
                prefix,
                prefixRange: prefixTok.range,
                target,
                range: { start: prefixTok.range.start, end: target.range.end },
            };
        }

        throw new FormulaError(
            'UNEXPECTED_TOKEN',
            `Unexpected token "${t1.raw}" after sheet prefix "${prefixTok.raw}"`,
            t1.range,
        );
    }

    private parseScopedRowRange(t1Idx: number, t1: FormulaToken): BinaryExpr {
        const row1 = parseRowAtom(t1.raw, this.maxRow);
        if (row1 === undefined) {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Invalid row reference "${t1.raw}" after sheet prefix`,
                t1.range,
            );
        }
        const colonIdx = this.peekNonWsIndex(t1Idx + 1);
        const colonTok = this.tokens[colonIdx];
        if (colonTok?.type !== 'operator' || colonTok.raw !== ':') {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Row reference "${t1.raw}" after sheet prefix must be part of a row range`,
                t1.range,
            );
        }
        const t2Idx = this.peekNonWsIndex(colonIdx + 1);
        const t2 = this.tokens[t2Idx];
        if (t2 === undefined) {
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                'Expected row reference after ":"',
                colonTok.range,
            );
        }
        if (t2.type !== 'number' && t2.type !== 'dollarAtom') {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Expected row reference after ":", got "${t2.raw}"`,
                t2.range,
            );
        }
        const row2 = parseRowAtom(t2.raw, this.maxRow);
        if (row2 === undefined) {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Invalid row reference "${t2.raw}"`,
                t2.range,
            );
        }
        if (this.hasSpillAfter(t2Idx)) {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Row reference "${t2.raw}" cannot be followed by "#" spill operator`,
                t2.range,
            );
        }
        this.pos = t2Idx + 1;
        return {
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'RowRef',
                row: row1.row,
                abs: row1.abs,
                raw: t1.raw,
                range: t1.range,
            },
            right: {
                type: 'RowRef',
                row: row2.row,
                abs: row2.abs,
                raw: t2.raw,
                range: t2.range,
            },
            range: { start: t1.range.start, end: t2.range.end },
        };
    }

    private tryExtendScopedCellArea(leftCell: CellRef, leftIdx: number): CellRef | BinaryExpr {
        const colonIdx = this.peekNonWsIndex(leftIdx + 1);
        const colonTok = this.tokens[colonIdx];
        if (colonTok?.type !== 'operator' || colonTok.raw !== ':') {
            return leftCell;
        }
        const t2Idx = this.peekNonWsIndex(colonIdx + 1);
        const t2 = this.tokens[t2Idx];
        if (
            t2 === undefined ||
            ((t2.type !== 'ident' || this.isTightLParenAfter(t2Idx)) && t2.type !== 'dollarAtom')
        ) {
            return leftCell;
        }
        const rightCell = parseCellAtom(t2.raw, this.maxRow, this.maxCol);
        if (rightCell === undefined) {
            return leftCell;
        }
        // 右端紧跟 `#` 溢出后缀时（如 `Sheet2!A1:B2#`）属于动态端点，不并入静态 ScopedRef
        if (this.hasSpillAfter(t2Idx)) {
            return leftCell;
        }
        this.pos = t2Idx + 1;
        const rightNode: CellRef = {
            type: 'CellRef',
            col: rightCell.col,
            row: rightCell.row,
            colAbs: rightCell.colAbs,
            rowAbs: rightCell.rowAbs,
            raw: t2.raw,
            range: t2.range,
        };
        return {
            type: 'BinaryExpr',
            op: ':',
            left: leftCell,
            right: rightNode,
            range: { start: leftCell.range.start, end: rightNode.range.end },
        };
    }

    private parseScopedDollarTarget(t1Idx: number, t1: FormulaToken): CellRef | BinaryExpr {
        const cell = parseCellAtom(t1.raw, this.maxRow, this.maxCol);
        if (cell !== undefined) {
            this.pos = t1Idx + 1;
            const leftCell: CellRef = {
                type: 'CellRef',
                col: cell.col,
                row: cell.row,
                colAbs: cell.colAbs,
                rowAbs: cell.rowAbs,
                raw: t1.raw,
                range: t1.range,
            };
            return this.tryExtendScopedCellArea(leftCell, t1Idx);
        }
        // `$1:$3` 或 `$A:$C` 复用 parseDollarAtom
        return this.parseDollarAtom(t1);
    }

    private parseScopedIdentTarget(
        t1Idx: number,
        t1: FormulaToken,
    ): CellRef | NameRef | BinaryExpr {
        if (this.isTightLParenAfter(t1Idx)) {
            this.pos = t1Idx + 1;
            return {
                type: 'NameRef',
                name: t1.raw,
                range: t1.range,
            };
        }
        if (isBooleanIdent(t1.raw)) {
            throw new FormulaError(
                'INVALID_REFERENCE',
                `Boolean literal "${t1.raw}" is not a valid sheet-scoped target`,
                t1.range,
            );
        }

        const cell = parseCellAtom(t1.raw, this.maxRow, this.maxCol);
        if (cell !== undefined) {
            this.pos = t1Idx + 1;
            const leftCell: CellRef = {
                type: 'CellRef',
                col: cell.col,
                row: cell.row,
                colAbs: cell.colAbs,
                rowAbs: cell.rowAbs,
                raw: t1.raw,
                range: t1.range,
            };
            return this.tryExtendScopedCellArea(leftCell, t1Idx);
        }

        const col1 = parseColAtom(t1.raw, this.maxCol);
        if (col1 !== undefined) {
            const colonIdx = this.peekNonWsIndex(t1Idx + 1);
            const colonTok = this.tokens[colonIdx];
            if (colonTok?.type === 'operator' && colonTok.raw === ':') {
                const t2Idx = this.peekNonWsIndex(colonIdx + 1);
                const t2 = this.tokens[t2Idx];
                if (
                    t2 !== undefined &&
                    !this.hasSpillAfter(t2Idx) &&
                    ((t2.type === 'ident' && !this.isTightLParenAfter(t2Idx)) ||
                        t2.type === 'dollarAtom')
                ) {
                    const col2 = parseColAtom(t2.raw, this.maxCol);
                    if (col2 !== undefined) {
                        this.pos = t2Idx + 1;
                        return {
                            type: 'BinaryExpr',
                            op: ':',
                            left: {
                                type: 'ColRef',
                                col: col1.col,
                                abs: col1.abs,
                                raw: t1.raw,
                                range: t1.range,
                            },
                            right: {
                                type: 'ColRef',
                                col: col2.col,
                                abs: col2.abs,
                                raw: t2.raw,
                                range: t2.range,
                            },
                            range: { start: t1.range.start, end: t2.range.end },
                        };
                    }
                }
            }
        }

        this.pos = t1Idx + 1;
        return {
            type: 'NameRef',
            name: t1.raw,
            range: t1.range,
        };
    }

    private parseGroupExpr(): GroupExpr {
        const openTok = this.tokens[this.pos];
        if (openTok === undefined || openTok.type !== 'lparen') {
            throw new FormulaError('UNEXPECTED_TOKEN', 'Expected "("', this.eofRange());
        }
        this.pos += 1;
        this.skipWhitespace();
        const peekClose = this.tokens[this.pos];
        if (peekClose?.type === 'rparen') {
            throw new FormulaError('UNEXPECTED_TOKEN', 'Empty parentheses "()" are not allowed', {
                start: openTok.range.start,
                end: peekClose.range.end,
            });
        }
        const inner = this.parseExpr(BP.NONE, true);
        this.skipWhitespace();
        const closeTok = this.tokens[this.pos];
        if (closeTok?.type !== 'rparen') {
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                'Expected closing ")"',
                closeTok?.range ?? this.eofRange(),
            );
        }
        this.pos += 1;
        return {
            type: 'GroupExpr',
            expr: inner,
            range: { start: openTok.range.start, end: closeTok.range.end },
        };
    }

    private parseCallSuffix(callee: FormulaExpr): CallExpr {
        const openTok = this.tokens[this.pos];
        if (openTok === undefined || openTok.type !== 'lparen') {
            throw new FormulaError('UNEXPECTED_TOKEN', 'Expected "("', this.eofRange());
        }
        this.pos += 1;
        this.skipWhitespace();

        const args: FormulaExpr[] = [];
        const firstTok = this.tokens[this.pos];
        if (firstTok?.type === 'rparen') {
            this.pos += 1;
            return {
                type: 'CallExpr',
                callee,
                args,
                range: { start: callee.range.start, end: firstTok.range.end },
            };
        }

        while (true) {
            this.skipWhitespace();
            const cur = this.tokens[this.pos];
            if (cur === undefined) {
                throw new FormulaError(
                    'UNEXPECTED_TOKEN',
                    'Unterminated function call, expected ")"',
                    this.eofRange(),
                );
            }

            if (cur.type === 'comma') {
                const missing: MissingArg = {
                    type: 'MissingArg',
                    range: { start: cur.range.start, end: cur.range.start },
                };
                args.push(missing);
                this.pos += 1;
                continue;
            }

            if (cur.type === 'rparen') {
                // 逗号后紧跟 `)` 的尾随省略参数（如 `F(1,)`、`F(,)`）
                const missing: MissingArg = {
                    type: 'MissingArg',
                    range: { start: cur.range.start, end: cur.range.start },
                };
                args.push(missing);
                this.pos += 1;
                return {
                    type: 'CallExpr',
                    callee,
                    args,
                    range: { start: callee.range.start, end: cur.range.end },
                };
            }

            // 函数参数上下文关闭逗号联合，其余算术/比较/引用运算符保持正常优先级
            args.push(this.parseExpr(BP.NONE, false));
            this.skipWhitespace();

            const sep = this.tokens[this.pos];
            if (sep?.type === 'comma') {
                this.pos += 1;
                continue;
            }
            if (sep?.type === 'rparen') {
                this.pos += 1;
                return {
                    type: 'CallExpr',
                    callee,
                    args,
                    range: { start: callee.range.start, end: sep.range.end },
                };
            }
            throw new FormulaError(
                'UNEXPECTED_TOKEN',
                `Expected "," or ")" in function call, got "${sep?.raw ?? 'EOF'}"`,
                sep?.range ?? this.eofRange(),
            );
        }
    }

    private parseArrayLiteral(): ArrayLiteral {
        const openTok = this.tokens[this.pos];
        if (openTok === undefined || openTok.type !== 'lbrace') {
            throw new FormulaError('INVALID_ARRAY_LITERAL', 'Expected "{"', this.eofRange());
        }
        this.pos += 1;
        this.skipWhitespace();

        if (this.tokens[this.pos]?.type === 'rbrace') {
            const closeTok = this.tokens[this.pos];
            throw new FormulaError('INVALID_ARRAY_LITERAL', 'Array literal cannot be empty', {
                start: openTok.range.start,
                end: closeTok?.range.end ?? openTok.range.end,
            });
        }

        const rows: ArrayItemExpr[][] = [];
        let expectedWidth: number | undefined;

        while (true) {
            const row: ArrayItemExpr[] = [];
            while (true) {
                row.push(this.parseArrayItem());
                this.skipWhitespace();
                const sep = this.tokens[this.pos];
                if (sep?.type === 'comma') {
                    this.pos += 1;
                    continue;
                }
                break;
            }

            if (expectedWidth === undefined) {
                expectedWidth = row.length;
            } else if (row.length !== expectedWidth) {
                throw new FormulaError(
                    'INVALID_ARRAY_LITERAL',
                    `Inconsistent row width in array literal: expected ${expectedWidth}, got ${row.length}`,
                    {
                        start: openTok.range.start,
                        end: this.tokens[this.pos]?.range.end ?? this.sourceLen,
                    },
                );
            }
            rows.push(row);

            const rowSep = this.tokens[this.pos];
            if (rowSep?.type === 'semicolon') {
                this.pos += 1;
                continue;
            }
            if (rowSep?.type === 'rbrace') {
                this.pos += 1;
                return {
                    type: 'ArrayLiteral',
                    rows,
                    range: { start: openTok.range.start, end: rowSep.range.end },
                };
            }
            throw new FormulaError(
                'INVALID_ARRAY_LITERAL',
                `Expected ",", ";", or "}" in array literal, got "${rowSep?.raw ?? 'EOF'}"`,
                rowSep?.range ?? { start: openTok.range.start, end: this.sourceLen },
            );
        }
    }

    private parseArrayItem(): ArrayItemExpr {
        this.skipWhitespace();
        const tok = this.tokens[this.pos];
        if (tok === undefined) {
            throw new FormulaError(
                'INVALID_ARRAY_LITERAL',
                'Unexpected end of array literal',
                this.eofRange(),
            );
        }

        if (tok.type === 'operator' && (tok.raw === '+' || tok.raw === '-')) {
            const op: '+' | '-' = tok.raw;
            this.pos += 1;
            this.skipWhitespace();
            const numTok = this.tokens[this.pos];
            if (numTok?.type !== 'number') {
                throw new FormulaError(
                    'INVALID_ARRAY_LITERAL',
                    `Expected number after "${op}" in array literal`,
                    numTok?.range ?? tok.range,
                );
            }
            this.pos += 1;
            const operand: NumberLiteral = {
                type: 'NumberLiteral',
                value: Number(numTok.raw),
                raw: numTok.raw,
                range: numTok.range,
            };
            return {
                type: 'UnaryExpr',
                op,
                operand,
                range: { start: tok.range.start, end: numTok.range.end },
            };
        }

        if (tok.type === 'number') {
            this.pos += 1;
            return {
                type: 'NumberLiteral',
                value: Number(tok.raw),
                raw: tok.raw,
                range: tok.range,
            };
        }

        if (tok.type === 'string') {
            this.pos += 1;
            return {
                type: 'StringLiteral',
                value: decodeStringLiteral(tok.raw),
                raw: tok.raw,
                range: tok.range,
            };
        }

        if (tok.type === 'error') {
            this.pos += 1;
            return {
                type: 'ErrorLiteral',
                value: tok.raw,
                range: tok.range,
            };
        }

        if (tok.type === 'ident' && isBooleanIdent(tok.raw)) {
            this.pos += 1;
            return {
                type: 'BooleanLiteral',
                value: tok.raw.toUpperCase() === 'TRUE',
                raw: tok.raw,
                range: tok.range,
            };
        }

        throw new FormulaError(
            'INVALID_ARRAY_LITERAL',
            `Invalid array literal element "${tok.raw}"`,
            tok.range,
        );
    }
}

/**
 * 解析不含前导 `=` 的 SpreadsheetML A1 公式文本为只读 AST。
 * @public
 */
export function parseFormula(source: string, options?: ParseFormulaOptions): FormulaExpr {
    const maxRow = validatePositiveInt(options?.maxRow ?? DEFAULT_MAX_ROW, 'maxRow');
    const maxCol = validatePositiveInt(options?.maxCol ?? DEFAULT_MAX_COL, 'maxCol');
    const maxDepth = validatePositiveInt(options?.maxDepth ?? DEFAULT_MAX_DEPTH, 'maxDepth');

    const tokens = tokenizeFormula(source);
    const parser = new FormulaParser(tokens, source.length, maxRow, maxCol, maxDepth);
    return parser.parseRoot();
}
