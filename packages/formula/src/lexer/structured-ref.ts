import { isNamePartChar, isNameStartChar } from '../primitives/constants.js';
import { FormulaError } from '../primitives/errors.js';
import type { TextRange } from '../primitives/errors.js';

/**
 * 表格结构化引用特殊项说明符（`[MS-XLSX]` §2.2.2）。
 * @public
 */
export type StructuredRefItem = 'All' | 'Data' | 'Headers' | 'Totals' | 'This Row';

/**
 * 解析后的结构化引用结构（`[MS-XLSX]` §2.2.2）。
 * @public
 */
export interface StructuredRefSpec {
    /** 外部工作簿标识（如 `[1]Sales[Amount]` 中的 `'1'`），本地表为 `undefined`。 */
    readonly workbook: string | undefined;
    /** 表格名称，表内公式省略表名时为 `undefined`。 */
    readonly table: string | undefined;
    /** 特殊项说明符列表（使用 `@` 简写时包含 `'This Row'`）。 */
    readonly items: readonly StructuredRefItem[];
    /** 是否采用 `@` 简写表示当前行。 */
    readonly shorthandThisRow: boolean;
    /** 起始列名（已解码单引号转义），未指定列时为 `undefined`。 */
    readonly startColumn: string | undefined;
    /** 列范围结束列名（已解码单引号转义），单列或未指定列时为 `undefined`。 */
    readonly endColumn: string | undefined;
}

const ITEM_KEYWORD_MAP: Readonly<Record<string, StructuredRefItem>> = {
    '#ALL': 'All',
    '#DATA': 'Data',
    '#HEADERS': 'Headers',
    '#TOTALS': 'Totals',
    '#THIS ROW': 'This Row',
};

const ESCAPABLE_CHARS = new Set(["'", '#', '[', ']', '@']);

function invalidStructuredRef(message: string, range: TextRange): never {
    throw new FormulaError('INVALID_STRUCTURED_REF', message, range);
}

function skipSpaces(text: string, pos: number): number {
    let i = pos;
    while (i < text.length && text.charCodeAt(i) === 0x20) {
        i += 1;
    }
    return i;
}

function readCodePointString(text: string, pos: number): string {
    const cp = text.codePointAt(pos);
    return cp === undefined ? '' : String.fromCodePoint(cp);
}

function validateTableName(name: string, range: TextRange): void {
    if (name.length === 0) {
        invalidStructuredRef('Empty table name in structured reference', range);
    }
    const first = readCodePointString(name, 0);
    if (!isNameStartChar(first)) {
        invalidStructuredRef(`Invalid table name start in structured reference: "${name}"`, range);
    }
    let i = first.length;
    while (i < name.length) {
        const ch = readCodePointString(name, i);
        if (!isNamePartChar(ch)) {
            invalidStructuredRef(`Invalid character in table name: "${name}"`, range);
        }
        i += ch.length;
    }
}

/**
 * 扫描从 `text[start]`（须为 `'['`）开始的平衡方括号组，正确跳过单引号转义（`'[`、`']`、`''` 等）。
 * 返回匹配 `']'` 之后的结束偏移；未闭合时返回 `-1`。
 */
export function scanBalancedBrackets(text: string, start: number): number {
    if (text.charCodeAt(start) !== 91) {
        return -1;
    }
    let depth = 0;
    let i = start;
    while (i < text.length) {
        const code = text.charCodeAt(i);
        if (code === 39) {
            // 单引号转义：跳过自身与后继单个字符
            if (i + 1 >= text.length) {
                return -1;
            }
            i += 2;
            continue;
        }
        if (code === 91) {
            depth += 1;
            i += 1;
            continue;
        }
        if (code === 93) {
            depth -= 1;
            i += 1;
            if (depth === 0) {
                return i;
            }
            continue;
        }
        i += 1;
    }
    return -1;
}

/**
 * 解码列名内容中的单引号转义（`'[`、`']`、`'#`、`'@`、`''`）。
 * 依据 `[MS-XLSX]` §2.2.2 与真实 Excel 写出行为，列名内部允许未转义的 `@`（如 `Table1[Amount(+@)]`），
 * 仅禁止未转义的 `[`、`]`、`#`。
 */
function decodeColumnName(rawCol: string, range: TextRange): string {
    if (rawCol.trim().length === 0) {
        invalidStructuredRef('Column name in structured reference cannot be empty', range);
    }
    let out = '';
    let i = 0;
    while (i < rawCol.length) {
        const ch = rawCol[i];
        if (ch === "'") {
            const next = rawCol[i + 1];
            if (next === undefined || !ESCAPABLE_CHARS.has(next)) {
                invalidStructuredRef(
                    `Invalid escape sequence in structured reference column name: "${rawCol}"`,
                    range,
                );
            }
            out += next;
            i += 2;
            continue;
        }
        if (ch === '[' || ch === ']' || ch === '#') {
            invalidStructuredRef(
                `Unescaped special character "${ch}" in structured reference column name`,
                range,
            );
        }
        out += ch;
        i += 1;
    }
    return out;
}

function parseItemKeyword(inner: string, range: TextRange): StructuredRefItem {
    const item = ITEM_KEYWORD_MAP[inner.toUpperCase()];
    if (item === undefined) {
        invalidStructuredRef(`Unknown structured reference item specifier: "[${inner}]"`, range);
    }
    return item;
}

function readBracketedSegment(
    text: string,
    start: number,
    range: TextRange,
): { readonly inner: string; readonly nextPos: number } {
    if (text.charCodeAt(start) !== 91) {
        invalidStructuredRef('Expected "[" in structured reference', range);
    }
    let i = start + 1;
    while (i < text.length) {
        const code = text.charCodeAt(i);
        if (code === 39) {
            if (i + 1 >= text.length) {
                invalidStructuredRef('Unterminated escape in structured reference', range);
            }
            i += 2;
            continue;
        }
        if (code === 91) {
            invalidStructuredRef('Unexpected nested "[" inside structured reference atom', range);
        }
        if (code === 93) {
            return { inner: text.slice(start + 1, i), nextPos: i + 1 };
        }
        i += 1;
    }
    invalidStructuredRef('Unclosed "[" in structured reference', range);
}

function parseBracketedColRange(
    text: string,
    start: number,
    range: TextRange,
): {
    readonly startColumn: string;
    readonly endColumn: string | undefined;
    readonly nextPos: number;
} {
    const first = readBracketedSegment(text, start, range);
    if (first.inner.startsWith('#')) {
        invalidStructuredRef(
            `Expected column specifier, got item specifier "[${first.inner}]"`,
            range,
        );
    }
    const startColumn = decodeColumnName(first.inner, range);
    let pos = skipSpaces(text, first.nextPos);
    if (pos < text.length && text.charCodeAt(pos) === 58) {
        // ':'
        pos = skipSpaces(text, pos + 1);
        const second = readBracketedSegment(text, pos, range);
        if (second.inner.startsWith('#')) {
            invalidStructuredRef(
                `Expected column specifier after ":", got "[${second.inner}]"`,
                range,
            );
        }
        const endColumn = decodeColumnName(second.inner, range);
        return { startColumn, endColumn, nextPos: second.nextPos };
    }
    return { startColumn, endColumn: undefined, nextPos: first.nextPos };
}

function isValidItemPair(first: StructuredRefItem, second: StructuredRefItem): boolean {
    return (first === 'Headers' && second === 'Data') || (first === 'Data' && second === 'Totals');
}

function parseIntraTableRef(
    intra: string,
    range: TextRange,
): Omit<StructuredRefSpec, 'workbook' | 'table'> {
    if (!intra.startsWith('[') || !intra.endsWith(']')) {
        invalidStructuredRef(
            `Intra-table reference must be enclosed in "[...]": "${intra}"`,
            range,
        );
    }
    const body = intra.slice(1, -1);

    // 1. 空括号 `[]`
    if (body.length === 0) {
        return {
            items: [],
            shorthandThisRow: false,
            startColumn: undefined,
            endColumn: undefined,
        };
    }

    // 2. 单个特殊项说明符 `[#All]` / `[#Data]` / `[#Headers]` / `[#Totals]` / `[#This Row]`
    if (body.startsWith('#')) {
        const item = parseItemKeyword(body, range);
        return {
            items: [item],
            shorthandThisRow: false,
            startColumn: undefined,
            endColumn: undefined,
        };
    }

    // 3. `@` 当前行简写：`[@]`、`[@Col]`、`[@[Unit Price]]`、`[@[Col1]:[Col2]]`
    if (body.startsWith('@')) {
        const rest = body.slice(1);
        if (rest.length === 0) {
            return {
                items: ['This Row'],
                shorthandThisRow: true,
                startColumn: undefined,
                endColumn: undefined,
            };
        }
        const trimmedStart = skipSpaces(rest, 0);
        if (trimmedStart < rest.length && rest.charCodeAt(trimmedStart) === 91) {
            const colRange = parseBracketedColRange(rest, trimmedStart, range);
            const after = skipSpaces(rest, colRange.nextPos);
            if (after !== rest.length) {
                invalidStructuredRef(
                    `Unexpected trailing content after "@" column range: "${intra}"`,
                    range,
                );
            }
            return {
                items: ['This Row'],
                shorthandThisRow: true,
                startColumn: colRange.startColumn,
                endColumn: colRange.endColumn,
            };
        }
        const col = decodeColumnName(rest, range);
        return {
            items: ['This Row'],
            shorthandThisRow: true,
            startColumn: col,
            endColumn: undefined,
        };
    }

    // 4. 复合嵌套语法：`[[#Headers],[#Data],[Col1]:[Col2]]`、`[[Col1]:[Col2]]`、`[[#Data]]` 等
    const firstNonSpace = skipSpaces(body, 0);
    if (firstNonSpace < body.length && body.charCodeAt(firstNonSpace) === 91) {
        const firstSeg = readBracketedSegment(body, firstNonSpace, range);
        const items: StructuredRefItem[] = [];

        if (firstSeg.inner.startsWith('#')) {
            items.push(parseItemKeyword(firstSeg.inner, range));
            let pos = skipSpaces(body, firstSeg.nextPos);
            if (pos === body.length) {
                return {
                    items,
                    shorthandThisRow: false,
                    startColumn: undefined,
                    endColumn: undefined,
                };
            }
            if (body.charCodeAt(pos) !== 44) {
                // ','
                invalidStructuredRef(
                    `Expected "," after structured reference item specifier: "${intra}"`,
                    range,
                );
            }
            pos = skipSpaces(body, pos + 1);
            if (pos >= body.length || body.charCodeAt(pos) !== 91) {
                invalidStructuredRef(
                    `Expected "[" after "," in structured reference: "${intra}"`,
                    range,
                );
            }

            // 预判下一段是否为第二个特殊项说明符或列范围
            const secondPeek = readBracketedSegment(body, pos, range);
            if (secondPeek.inner.startsWith('#')) {
                const secondItem = parseItemKeyword(secondPeek.inner, range);
                const firstItem = items[0];
                if (firstItem === undefined || !isValidItemPair(firstItem, secondItem)) {
                    invalidStructuredRef(
                        `Invalid structured reference item combination: "[#${firstItem}],[#${secondItem}]"`,
                        range,
                    );
                }
                items.push(secondItem);
                pos = skipSpaces(body, secondPeek.nextPos);
                if (pos === body.length) {
                    return {
                        items,
                        shorthandThisRow: false,
                        startColumn: undefined,
                        endColumn: undefined,
                    };
                }
                if (body.charCodeAt(pos) !== 44) {
                    invalidStructuredRef(
                        `Expected "," after structured reference item list: "${intra}"`,
                        range,
                    );
                }
                pos = skipSpaces(body, pos + 1);
            }

            const colRange = parseBracketedColRange(body, pos, range);
            const after = skipSpaces(body, colRange.nextPos);
            if (after !== body.length) {
                invalidStructuredRef(
                    `Unexpected trailing content in structured reference: "${intra}"`,
                    range,
                );
            }
            return {
                items,
                shorthandThisRow: false,
                startColumn: colRange.startColumn,
                endColumn: colRange.endColumn,
            };
        }

        // 无特殊项前缀：纯嵌套列或列范围 `[[Col]]` / `[[Col1]:[Col2]]`
        const colRange = parseBracketedColRange(body, firstNonSpace, range);
        const after = skipSpaces(body, colRange.nextPos);
        if (after !== body.length) {
            invalidStructuredRef(
                `Unexpected trailing content after column range: "${intra}"`,
                range,
            );
        }
        return {
            items: [],
            shorthandThisRow: false,
            startColumn: colRange.startColumn,
            endColumn: colRange.endColumn,
        };
    }

    // 5. 简单单列 `[Amount]`、`[Unit Price]`、`[Price '[USD']]`
    const col = decodeColumnName(body, range);
    return {
        items: [],
        shorthandThisRow: false,
        startColumn: col,
        endColumn: undefined,
    };
}

/**
 * 解析完整结构化引用文本（支持本地表、表内省略表名与外部工作簿 `[1]Sales[Amount]`）。
 */
export function parseStructuredRef(raw: string, baseOffset = 0): StructuredRefSpec {
    const range: TextRange = { start: baseOffset, end: baseOffset + raw.length };
    if (raw.length < 2) {
        invalidStructuredRef(`Invalid structured reference: "${raw}"`, range);
    }

    let workbook: string | undefined;
    let table: string | undefined;
    let intraStart: number;

    if (raw.startsWith('[')) {
        const firstEnd = scanBalancedBrackets(raw, 0);
        if (firstEnd === -1) {
            throw new FormulaError(
                'UNTERMINATED_STRUCTURED_REF',
                `Unterminated structured reference: "${raw}"`,
                range,
            );
        }
        if (firstEnd === raw.length) {
            // 表内省略表名：`[#Data]`、`[@Col]`、`[[#Headers],[Col]]`、`[]` 等
            intraStart = 0;
        } else {
            // 外部工作簿表引用：`[1]Sales[Amount]`
            const wb = raw.slice(1, firstEnd - 1);
            if (wb.length === 0 || wb.includes('[') || wb.includes(']')) {
                invalidStructuredRef(
                    `Invalid external workbook prefix in structured reference: "${raw}"`,
                    range,
                );
            }
            const nextBracket = raw.indexOf('[', firstEnd);
            if (nextBracket === -1) {
                invalidStructuredRef(
                    `Missing intra-table reference after table name: "${raw}"`,
                    range,
                );
            }
            const tableName = raw.slice(firstEnd, nextBracket);
            validateTableName(tableName, range);
            workbook = wb;
            table = tableName;
            intraStart = nextBracket;
        }
    } else {
        const firstBracket = raw.indexOf('[');
        if (firstBracket === -1) {
            invalidStructuredRef(`Missing "[" in structured reference: "${raw}"`, range);
        }
        const tableName = raw.slice(0, firstBracket);
        validateTableName(tableName, range);
        table = tableName;
        intraStart = firstBracket;
    }

    const intraEnd = scanBalancedBrackets(raw, intraStart);
    if (intraEnd === -1) {
        throw new FormulaError(
            'UNTERMINATED_STRUCTURED_REF',
            `Unterminated structured reference: "${raw}"`,
            range,
        );
    }
    if (intraEnd !== raw.length) {
        invalidStructuredRef(
            `Unexpected trailing content after structured reference: "${raw}"`,
            range,
        );
    }

    const intra = parseIntraTableRef(raw.slice(intraStart, intraEnd), range);
    return {
        workbook,
        table,
        ...intra,
    };
}
