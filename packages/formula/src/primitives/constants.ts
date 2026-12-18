/** 默认 Excel 网格最大行数（ECMA-376 Part 1 §18.17.5.1）。 */
export const DEFAULT_MAX_ROW = 1_048_576;

/** 默认 Excel 网格最大列数（XFD，ECMA-376 Part 1 §18.17.5.1）。 */
export const DEFAULT_MAX_COL = 16_384;

/** 默认最大表达式递归嵌套深度。 */
export const DEFAULT_MAX_DEPTH = 256;

/**
 * 全部支持的错误字面量（按长度降序排列以供前缀匹配）：
 * - 经典 8 项（ECMA-376 Part 1 §18.17.2.1）
 * - 现代 Excel 扩展 6 项
 */
export const ERROR_LITERALS: readonly string[] = [
    '#GETTING_DATA',
    '#CONNECT!',
    '#BLOCKED!',
    '#UNKNOWN!',
    '#DIV/0!',
    '#VALUE!',
    '#SPILL!',
    '#FIELD!',
    '#NAME?',
    '#NULL!',
    '#CALC!',
    '#NUM!',
    '#REF!',
    '#N/A',
];

const ERROR_LITERAL_SET = new Set<string>(ERROR_LITERALS);

/** Pratt 运算符结合力常量表（与 docs/design/formula.md §4.1 一致）。 */
export const BP = {
    NONE: 0,
    COMPARE: 10,
    CONCAT: 20,
    ADD: 30,
    MUL: 40,
    POWER: 50,
    UNARY: 60,
    PERCENT: 70,
    UNION: 80,
    IMPLICIT_INTERSECT: 85,
    INTERSECT: 90,
    RANGE: 100,
    POSTFIX_CALL_SPILL: 110,
} as const;

const UNICODE_LETTER_RE = /^\p{L}$/u;
const UNICODE_IDENT_PART_RE = /^[\p{L}\p{N}_.]$/u;

/** 判断 UTF-16 码元是否为公式空白字符（空格、Tab、LF、CR）。 */
export function isFormulaWhitespaceCode(code: number): boolean {
    return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d;
}

/** 判断单个字符（支持 Unicode 字母）是否合法作为名称起始字符（ECMA-376 §18.17.2.5）。 */
export function isNameStartChar(ch: string): boolean {
    const code = ch.charCodeAt(0);
    if (
        (code >= 65 && code <= 90) ||
        (code >= 97 && code <= 122) ||
        code === 95 || // '_'
        code === 92 // '\'
    ) {
        return true;
    }
    return code >= 0x80 && UNICODE_LETTER_RE.test(ch);
}

/** 判断单个字符（支持 Unicode 字母/数字）是否合法作为名称后续字符（ECMA-376 §18.17.2.5）。 */
export function isNamePartChar(ch: string): boolean {
    const code = ch.charCodeAt(0);
    if (
        (code >= 65 && code <= 90) ||
        (code >= 97 && code <= 122) ||
        (code >= 48 && code <= 57) ||
        code === 95 || // '_'
        code === 46 // '.'
    ) {
        return true;
    }
    return code >= 0x80 && UNICODE_IDENT_PART_RE.test(ch);
}

/** 判断字符串是否为已识别的错误字面量（大小写不敏感）。 */
export function isErrorLiteral(raw: string): boolean {
    return ERROR_LITERAL_SET.has(raw.toUpperCase());
}

/**
 * 从 `source[start]`（须为 `'#'`）尝试匹配已知错误字面量（大小写不敏感）。
 * 匹配成功返回结束偏移，否则返回 `-1`。
 */
export function matchErrorLiteral(source: string, start: number): number {
    if (source.charCodeAt(start) !== 35) {
        return -1;
    }
    const remaining = source.length - start;
    for (const literal of ERROR_LITERALS) {
        const len = literal.length;
        if (remaining < len) {
            continue;
        }
        if (source.slice(start, start + len).toUpperCase() !== literal) {
            continue;
        }
        // 以字母结尾的错误字面量（如 #N/A、#GETTING_DATA）需确认后继不是名称字符（按完整 Unicode 码点判定）
        const lastChar = literal.charCodeAt(len - 1);
        const endsWithAlpha = lastChar >= 65 && lastChar <= 90;
        if (endsWithAlpha && start + len < source.length) {
            const nextCodePoint = source.codePointAt(start + len);
            if (
                nextCodePoint !== undefined &&
                isNamePartChar(String.fromCodePoint(nextCodePoint))
            ) {
                continue;
            }
        }
        return start + len;
    }
    return -1;
}
