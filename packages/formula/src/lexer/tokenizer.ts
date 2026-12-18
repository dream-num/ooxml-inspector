import {
    isFormulaWhitespaceCode,
    isNamePartChar,
    isNameStartChar,
    matchErrorLiteral,
} from '../primitives/constants.js';
import { FormulaError } from '../primitives/errors.js';
import type { TextRange } from '../primitives/errors.js';
import { parseSheetPrefix } from './sheet-prefix.js';
import { parseStructuredRef, scanBalancedBrackets } from './structured-ref.js';

/**
 * 纯词法 token 类型（不做上下文消歧或网格上限判定）。
 * @public
 */
export type FormulaTokenType =
    | 'whitespace'
    | 'number'
    | 'string'
    | 'error'
    | 'ident'
    | 'dollarAtom'
    | 'sheetPrefix'
    | 'structuredRef'
    | 'operator'
    | 'lparen'
    | 'rparen'
    | 'lbrace'
    | 'rbrace'
    | 'comma'
    | 'semicolon';

/**
 * 词法扫描产出的只读 token，保留原始文本与 UTF-16 源码区间。
 * @public
 */
export interface FormulaToken {
    readonly type: FormulaTokenType;
    readonly raw: string;
    readonly range: TextRange;
}

function isAsciiDigit(code: number): boolean {
    return code >= 48 && code <= 57;
}

function isAsciiLetter(code: number): boolean {
    return (code >= 65 && code <= 90) || (code >= 97 && code <= 122);
}

function readCodePointString(source: string, pos: number): string {
    const cp = source.codePointAt(pos);
    return cp === undefined ? '' : String.fromCodePoint(cp);
}

function scanIdentEnd(source: string, start: number): number {
    const first = readCodePointString(source, start);
    if (first.length === 0 || !isNameStartChar(first)) {
        return start;
    }
    let pos = start + first.length;
    while (pos < source.length) {
        const ch = readCodePointString(source, pos);
        if (!isNamePartChar(ch)) {
            break;
        }
        pos += ch.length;
    }
    return pos;
}

function isPureAsciiLetters(source: string, start: number, end: number): boolean {
    if (start >= end) {
        return false;
    }
    for (let i = start; i < end; i += 1) {
        if (!isAsciiLetter(source.charCodeAt(i))) {
            return false;
        }
    }
    return true;
}

function scanNumberEnd(source: string, start: number): number {
    const len = source.length;
    let pos = start;

    while (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
        pos += 1;
    }
    if (pos < len && source.charCodeAt(pos) === 46) {
        // '.'
        pos += 1;
        while (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
            pos += 1;
        }
    }

    // 科学计数法仅在 `[eE][+-]?[0-9]+` 完整存在时吸收
    if (pos < len) {
        const expCode = source.charCodeAt(pos);
        if (expCode === 101 || expCode === 69) {
            // 'e' | 'E'
            let expPos = pos + 1;
            if (expPos < len) {
                const signCode = source.charCodeAt(expPos);
                if (signCode === 43 || signCode === 45) {
                    // '+' | '-'
                    expPos += 1;
                }
            }
            if (expPos < len && isAsciiDigit(source.charCodeAt(expPos))) {
                pos = expPos + 1;
                while (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
                    pos += 1;
                }
            }
        }
    }

    return pos;
}

function scanQuotedSheetPrefixEnd(source: string, start: number): number {
    const len = source.length;
    let pos = start + 1; // 跳过起始 `'`
    while (pos < len) {
        if (source.charCodeAt(pos) === 39) {
            if (pos + 1 < len && source.charCodeAt(pos + 1) === 39) {
                pos += 2;
                continue;
            }
            pos += 1; // 消费闭合 `'`
            if (pos >= len || source.charCodeAt(pos) !== 33) {
                throw new FormulaError(
                    'INVALID_SHEET_PREFIX',
                    'Quoted sheet prefix must be immediately followed by "!"',
                    { start, end: pos },
                );
            }
            return pos + 1; // 消费 `!`
        }
        pos += 1;
    }
    throw new FormulaError('UNTERMINATED_SHEET_PREFIX', 'Unterminated quoted sheet prefix', {
        start,
        end: len,
    });
}

function scanDollarAtomEnd(source: string, start: number): number {
    const len = source.length;
    let pos = start + 1; // 跳过首 `$`
    if (pos >= len) {
        throw new FormulaError('UNEXPECTED_CHAR', 'Unexpected "$"', { start, end: start + 1 });
    }

    const nextCode = source.charCodeAt(pos);
    if (isAsciiLetter(nextCode)) {
        while (pos < len && isAsciiLetter(source.charCodeAt(pos))) {
            pos += 1;
        }
        if (pos < len && source.charCodeAt(pos) === 36) {
            // `$A$1`
            if (pos + 1 < len && isAsciiDigit(source.charCodeAt(pos + 1))) {
                pos += 2;
                while (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
                    pos += 1;
                }
            }
        } else if (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
            // `$A1`
            while (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
                pos += 1;
            }
        }
        return pos;
    }

    if (isAsciiDigit(nextCode)) {
        while (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
            pos += 1;
        }
        return pos;
    }

    throw new FormulaError('UNEXPECTED_CHAR', 'Unexpected "$"', { start, end: start + 1 });
}

function hasNoNestedBracketOrEscape(source: string, start: number, end: number): boolean {
    for (let i = start + 1; i < end - 1; i += 1) {
        const code = source.charCodeAt(i);
        if (code === 91 || code === 93 || code === 39) {
            return false;
        }
    }
    return true;
}

/**
 * 单遍无损词法扫描 SpreadsheetML 公式（不含前导 `=`）。
 * 保证 `tokens.map((t) => t.raw).join('') === source` 且区间首尾连续覆盖 `[0, source.length)`。
 * @public
 */
export function tokenizeFormula(source: string): readonly FormulaToken[] {
    const tokens: FormulaToken[] = [];
    const len = source.length;
    let pos = 0;
    let lastSignificantType: FormulaTokenType | 'colon' | undefined;

    const push = (type: FormulaTokenType, start: number, end: number): void => {
        const raw = source.slice(start, end);
        tokens.push({
            type,
            raw,
            range: { start, end },
        });
        if (type !== 'whitespace') {
            lastSignificantType = type === 'operator' && raw === ':' ? 'colon' : type;
        }
    };

    while (pos < len) {
        const start = pos;
        const code = source.charCodeAt(pos);

        // 1. 空白
        if (isFormulaWhitespaceCode(code)) {
            pos += 1;
            while (pos < len && isFormulaWhitespaceCode(source.charCodeAt(pos))) {
                pos += 1;
            }
            push('whitespace', start, pos);
            continue;
        }

        // 2. 字符串字面量 `"..."`（内部 `""` 转义）
        if (code === 34) {
            pos += 1;
            let closed = false;
            while (pos < len) {
                if (source.charCodeAt(pos) === 34) {
                    if (pos + 1 < len && source.charCodeAt(pos + 1) === 34) {
                        pos += 2;
                        continue;
                    }
                    pos += 1;
                    closed = true;
                    break;
                }
                pos += 1;
            }
            if (!closed) {
                throw new FormulaError('UNTERMINATED_STRING', 'Unterminated string literal', {
                    start,
                    end: len,
                });
            }
            push('string', start, pos);
            continue;
        }

        // 3. 数字字面量（整数、小数、`.5`、`5.`、科学计数法）
        if (
            isAsciiDigit(code) ||
            (code === 46 && pos + 1 < len && isAsciiDigit(source.charCodeAt(pos + 1)))
        ) {
            pos = scanNumberEnd(source, start);
            push('number', start, pos);
            continue;
        }

        // 4. 错误字面量 vs `#` 溢出后缀运算符
        if (code === 35) {
            const errEnd = matchErrorLiteral(source, start);
            if (errEnd !== -1) {
                pos = errEnd;
                push('error', start, pos);
            } else {
                pos = start + 1;
                push('operator', start, pos);
            }
            continue;
        }

        // 5. 单引号工作表前缀 `'...'!`
        if (code === 39) {
            pos = scanQuotedSheetPrefixEnd(source, start);
            parseSheetPrefix(source.slice(start, pos), start);
            push('sheetPrefix', start, pos);
            continue;
        }

        // 6. `[` 起始：外部工作簿表前缀 `[1]!` / `[1]Sheet1!` / `[1]Sheet1:Sheet3!`、
        //    外部表结构化引用 `[1]Sales[Col]`、或表内省略表名的结构化引用 `[#Data]` / `[[#This Row],[Col]]` / `[]`
        if (code === 91) {
            const firstEnd = scanBalancedBrackets(source, start);
            if (firstEnd === -1) {
                throw new FormulaError(
                    'UNTERMINATED_STRUCTURED_REF',
                    'Unterminated bracket expression',
                    { start, end: len },
                );
            }

            if (hasNoNestedBracketOrEscape(source, start, firstEnd)) {
                // 6a. `[1]!`
                if (firstEnd < len && source.charCodeAt(firstEnd) === 33) {
                    pos = firstEnd + 1;
                    parseSheetPrefix(source.slice(start, pos), start);
                    push('sheetPrefix', start, pos);
                    continue;
                }

                // 6b. `[1]Sheet1!`、`[1]Sheet1:Sheet3!` 或 `[1]Sales[...]`
                if (firstEnd < len && isNameStartChar(readCodePointString(source, firstEnd))) {
                    const name1End = scanIdentEnd(source, firstEnd);
                    if (name1End < len && source.charCodeAt(name1End) === 33) {
                        pos = name1End + 1;
                        parseSheetPrefix(source.slice(start, pos), start);
                        push('sheetPrefix', start, pos);
                        continue;
                    }
                    if (
                        name1End + 1 < len &&
                        source.charCodeAt(name1End) === 58 &&
                        isNameStartChar(readCodePointString(source, name1End + 1))
                    ) {
                        const name2End = scanIdentEnd(source, name1End + 1);
                        if (name2End < len && source.charCodeAt(name2End) === 33) {
                            pos = name2End + 1;
                            parseSheetPrefix(source.slice(start, pos), start);
                            push('sheetPrefix', start, pos);
                            continue;
                        }
                    }
                    if (name1End < len && source.charCodeAt(name1End) === 91) {
                        const intraEnd = scanBalancedBrackets(source, name1End);
                        if (intraEnd === -1) {
                            throw new FormulaError(
                                'UNTERMINATED_STRUCTURED_REF',
                                'Unterminated structured reference',
                                { start, end: len },
                            );
                        }
                        pos = intraEnd;
                        parseStructuredRef(source.slice(start, pos), start);
                        push('structuredRef', start, pos);
                        continue;
                    }
                }
            }

            // 6c. 表内省略表名的结构化引用
            pos = firstEnd;
            parseStructuredRef(source.slice(start, pos), start);
            push('structuredRef', start, pos);
            continue;
        }

        // 7. `$` 起始的 dollarAtom（`$A$1`、`$A1`、`$A`、`$1`）
        if (code === 36) {
            pos = scanDollarAtomEnd(source, start);
            push('dollarAtom', start, pos);
            continue;
        }

        // 8. 括号与分隔符
        if (code === 40) {
            pos = start + 1;
            push('lparen', start, pos);
            continue;
        }
        if (code === 41) {
            pos = start + 1;
            push('rparen', start, pos);
            continue;
        }
        if (code === 123) {
            pos = start + 1;
            push('lbrace', start, pos);
            continue;
        }
        if (code === 125) {
            pos = start + 1;
            push('rbrace', start, pos);
            continue;
        }
        if (code === 44) {
            pos = start + 1;
            push('comma', start, pos);
            continue;
        }
        if (code === 59) {
            pos = start + 1;
            push('semicolon', start, pos);
            continue;
        }

        // 9. 多字符比较运算符与单字符运算符
        if (code === 60) {
            // '<' | '<>' | '<='
            const nextCode = pos + 1 < len ? source.charCodeAt(pos + 1) : -1;
            pos = nextCode === 62 || nextCode === 61 ? start + 2 : start + 1;
            push('operator', start, pos);
            continue;
        }
        if (code === 62) {
            // '>' | '>='
            const nextCode = pos + 1 < len ? source.charCodeAt(pos + 1) : -1;
            pos = nextCode === 61 ? start + 2 : start + 1;
            push('operator', start, pos);
            continue;
        }
        if (
            code === 58 || // ':'
            code === 94 || // '^'
            code === 42 || // '*'
            code === 47 || // '/'
            code === 43 || // '+'
            code === 45 || // '-'
            code === 38 || // '&'
            code === 61 || // '='
            code === 37 || // '%'
            code === 64 // '@'
        ) {
            pos = start + 1;
            push('operator', start, pos);
            continue;
        }

        // 10. 标识符 / `A$1` dollarAtom / 非引号表前缀 / 表结构化引用
        const ch = readCodePointString(source, start);
        if (isNameStartChar(ch)) {
            const identEnd = scanIdentEnd(source, start);

            // 10a. `A$1` 形态的 dollarAtom
            if (
                identEnd + 1 < len &&
                source.charCodeAt(identEnd) === 36 &&
                isAsciiDigit(source.charCodeAt(identEnd + 1)) &&
                isPureAsciiLetters(source, start, identEnd)
            ) {
                pos = identEnd + 2;
                while (pos < len && isAsciiDigit(source.charCodeAt(pos))) {
                    pos += 1;
                }
                push('dollarAtom', start, pos);
                continue;
            }

            // 10b. 非引号单表前缀 `Sheet1!`
            if (identEnd < len && source.charCodeAt(identEnd) === 33) {
                pos = identEnd + 1;
                parseSheetPrefix(source.slice(start, pos), start);
                push('sheetPrefix', start, pos);
                continue;
            }

            // 10c. 结构化引用 `Table1[...]`
            if (identEnd < len && source.charCodeAt(identEnd) === 91) {
                const intraEnd = scanBalancedBrackets(source, identEnd);
                if (intraEnd === -1) {
                    throw new FormulaError(
                        'UNTERMINATED_STRUCTURED_REF',
                        'Unterminated structured reference',
                        { start, end: len },
                    );
                }
                pos = intraEnd;
                parseStructuredRef(source.slice(start, pos), start);
                push('structuredRef', start, pos);
                continue;
            }

            // 10d. 非引号 3D 表前缀 `Sheet1:Sheet3!`（不紧接已有表前缀或冒号，避免吞掉 `Sheet2!A1:Sheet2!B2` 与 `Sheet2!A1:B2:Sheet2!C2`）
            if (
                lastSignificantType !== 'sheetPrefix' &&
                lastSignificantType !== 'colon' &&
                identEnd + 1 < len &&
                source.charCodeAt(identEnd) === 58 &&
                isNameStartChar(readCodePointString(source, identEnd + 1))
            ) {
                const name2End = scanIdentEnd(source, identEnd + 1);
                if (name2End < len && source.charCodeAt(name2End) === 33) {
                    pos = name2End + 1;
                    parseSheetPrefix(source.slice(start, pos), start);
                    push('sheetPrefix', start, pos);
                    continue;
                }
            }

            // 10e. 普通标识符
            pos = identEnd;
            push('ident', start, pos);
            continue;
        }

        throw new FormulaError('UNEXPECTED_CHAR', `Unexpected character "${ch}"`, {
            start,
            end: start + ch.length,
        });
    }

    return tokens;
}
