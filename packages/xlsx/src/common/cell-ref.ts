import { trimXmlWs } from './xml-attr.js';

/** 解析后的 1-based A1 单元格坐标。 */
export interface ParsedCellRef {
    readonly ref: string;
    readonly row: number;
    readonly col: number;
}

/**
 * 1-based 闭区间矩形单元格区域（对应 OOXML `ST_Ref`）。
 * @public
 */
export interface CellRange {
    /** 规范化大写区域引用（单格如 `'A1'`，区域如 `'A1:D10'`）。 */
    readonly ref: string;
    readonly startRow: number;
    readonly startCol: number;
    readonly endRow: number;
    readonly endCol: number;
}

/**
 * 解析 A1 单元格坐标（如 `"A1"`、`"aa10"`），列字母 ASCII 大小写不敏感。
 * 非法格式或超出安全整数范围时返回 `undefined`。
 */
export function parseCellRef(raw: string): ParsedCellRef | undefined {
    const len = raw.length;
    if (len < 2) {
        return undefined;
    }

    let i = 0;
    let col = 0;
    let hasLower = false;

    while (i < len) {
        const ch = raw.charCodeAt(i);
        if (ch >= 65 && ch <= 90) {
            col = col * 26 + (ch - 64);
        } else if (ch >= 97 && ch <= 122) {
            hasLower = true;
            col = col * 26 + (ch - 96);
        } else {
            break;
        }
        if (!Number.isSafeInteger(col)) {
            return undefined;
        }
        i += 1;
    }

    if (i === 0 || i === len) {
        return undefined;
    }

    // 行号不能以 '0' 开头
    const firstDigit = raw.charCodeAt(i);
    if (firstDigit < 49 || firstDigit > 57) {
        return undefined;
    }

    let row = firstDigit - 48;
    i += 1;

    while (i < len) {
        const ch = raw.charCodeAt(i);
        if (ch < 48 || ch > 57) {
            return undefined;
        }
        row = row * 10 + (ch - 48);
        if (!Number.isSafeInteger(row)) {
            return undefined;
        }
        i += 1;
    }

    return {
        ref: hasLower ? raw.toUpperCase() : raw,
        row,
        col,
    };
}

/**
 * 解析 OOXML `ST_Ref` 单格或矩形区域引用（如 `"C4"`、`"a1:d10"`、`"C4:C4"`）。
 * 要求左上角行列号不大于右下角行列号；非法格式或倒置范围时返回 `undefined`。
 */
export function parseCellRange(raw: string): CellRange | undefined {
    const colonIdx = raw.indexOf(':');
    if (colonIdx === -1) {
        const single = parseCellRef(raw);
        if (single === undefined) {
            return undefined;
        }
        return {
            ref: single.ref,
            startRow: single.row,
            startCol: single.col,
            endRow: single.row,
            endCol: single.col,
        };
    }

    if (raw.indexOf(':', colonIdx + 1) !== -1) {
        return undefined;
    }

    const start = parseCellRef(raw.slice(0, colonIdx));
    const end = parseCellRef(raw.slice(colonIdx + 1));
    if (start === undefined || end === undefined) {
        return undefined;
    }

    if (start.row > end.row || start.col > end.col) {
        return undefined;
    }

    return {
        ref: `${start.ref}:${end.ref}`,
        startRow: start.row,
        startCol: start.col,
        endRow: end.row,
        endCol: end.col,
    };
}

/**
 * 解析 ASCII 列字母为 1-based 列号（如 `"A"` -> `1`、`"aa"` -> `27`）；非法或溢出时返回 `undefined`。
 */
export function parseColRef(raw: string): number | undefined {
    const len = raw.length;
    if (len === 0) {
        return undefined;
    }
    let col = 0;
    for (let i = 0; i < len; i++) {
        const ch = raw.charCodeAt(i);
        if (ch >= 65 && ch <= 90) {
            col = col * 26 + (ch - 64);
        } else if (ch >= 97 && ch <= 122) {
            col = col * 26 + (ch - 96);
        } else {
            return undefined;
        }
        if (!Number.isSafeInteger(col)) {
            return undefined;
        }
    }
    return col;
}

/**
 * 将 1-based `(row, col)` 格式化为大写 A1 坐标（如 `(1, 27)` -> `"AA1"`）。
 */
export function formatCellRef(row: number, col: number): string {
    let remaining = col;
    let letters = '';
    while (remaining > 0) {
        const rem = (remaining - 1) % 26;
        letters = String.fromCharCode(65 + rem) + letters;
        remaining = Math.floor((remaining - 1) / 26);
    }
    return `${letters}${row}`;
}

/**
 * 将 1-based 矩形坐标格式化为大写区域引用（单格为 `"A1"`，多格为 `"A1:C3"`）。
 */
export function formatCellRange(
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
): string {
    const startRef = formatCellRef(startRow, startCol);
    if (startRow === endRow && startCol === endCol) {
        return startRef;
    }
    return `${startRef}:${formatCellRef(endRow, endCol)}`;
}

/** 判断 1-based `(row, col)` 是否落在闭区间 `range` 内。 */
export function rangeContains(range: CellRange, row: number, col: number): boolean {
    return (
        row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol
    );
}

/** 将 A1 坐标规范化为大写形式；非法时返回 `undefined`。 */
export function normalizeCellRef(raw: string): string | undefined {
    return parseCellRef(raw)?.ref;
}

/**
 * 校验空白分隔的 `ST_Sqref`（`ST_Ref` 列表），返回全部解析后的区域；空串或任一区间非法时返回 `undefined`。
 */
export function parseSqref(raw: string): readonly CellRange[] | undefined {
    const trimmed = raw.trim();
    if (trimmed.length === 0) {
        return undefined;
    }
    const tokens = trimmed.split(/\s+/);
    const ranges: CellRange[] = [];
    for (const token of tokens) {
        const range = parseCellRange(token);
        if (range === undefined) {
            return undefined;
        }
        ranges.push(range);
    }
    return ranges;
}

/** [MS-XLSX] §2.7.2 允许 #REF! 单独出现，此时数据验证不覆盖任何区域。 */
export function parseX14DataValidationSqref(raw: string): readonly CellRange[] | undefined {
    return trimXmlWs(raw) === '#REF!' ? [] : parseSqref(raw);
}

/** 将整行或整列简写展开至 Excel 网格边界。 */
export function parseWholeRowOrColumnRange(raw: string): CellRange | undefined {
    const rows = /^([1-9]\d{0,6}):([1-9]\d{0,6})$/.exec(raw);
    if (rows) {
        const startRow = Number(rows[1]);
        const endRow = Number(rows[2]);
        if (startRow > endRow || endRow > 1_048_576) return undefined;
        return {
            startRow,
            endRow,
            startCol: 1,
            endCol: 16_384,
            ref: formatCellRange(startRow, 1, endRow, 16_384),
        };
    }
    const colon = raw.indexOf(':');
    if (colon < 1) return undefined;
    const startCol = parseColRef(raw.slice(0, colon));
    const endCol = parseColRef(raw.slice(colon + 1));
    if (startCol === undefined || endCol === undefined || startCol > endCol || endCol > 16_384)
        return undefined;
    return {
        startRow: 1,
        endRow: 1_048_576,
        startCol,
        endCol,
        ref: formatCellRange(1, startCol, 1_048_576, endCol),
    };
}

/** 按声明顺序解析允许整行、整列简写的区域列表。 */
export function parseWholeRowOrColumnSqref(
    raw: string,
): { readonly ranges: readonly CellRange[]; readonly hadShorthand: boolean } | undefined {
    const trimmed = raw.trim();
    if (!trimmed) return undefined;
    const ranges: CellRange[] = [];
    let hadShorthand = false;
    for (const token of trimmed.split(/\s+/)) {
        const explicit = parseCellRange(token);
        const range = explicit ?? parseWholeRowOrColumnRange(token);
        if (!range) return undefined;
        ranges.push(range);
        hadShorthand ||= !explicit;
    }
    return { ranges, hadShorthand };
}

const ABSOLUTE_CELL_RANGE_PATTERN = /^\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?$/;

export interface LenientCellRange {
    readonly range: CellRange;
    readonly hadAbsolute: boolean;
}

/**
 * 解析允许第三方绝对引用 `$` 标记的 A1 区域（如 `"$A$3:$I$9"`）。
 * `$` 仅允许出现在列/行前且去掉 `$` 后仍须满足 `parseCellRange` 的安全整数与顺序约束。
 */
export function parseLenientCellRange(raw: string): LenientCellRange | undefined {
    if (!raw.includes('$')) {
        const range = parseCellRange(raw);
        return range !== undefined ? { range, hadAbsolute: false } : undefined;
    }
    if (!ABSOLUTE_CELL_RANGE_PATTERN.test(raw)) {
        return undefined;
    }
    const range = parseCellRange(raw.replaceAll('$', ''));
    return range !== undefined ? { range, hadAbsolute: true } : undefined;
}

/** 逐项校验允许绝对标记的区域列表，任一项非法时拒绝整个声明。 */
export function parseLenientSqref(
    raw: string,
): { readonly ranges: readonly CellRange[]; readonly hadAbsolute: boolean } | undefined {
    const trimmed = raw.trim();
    if (!trimmed) return undefined;
    const ranges: CellRange[] = [];
    let hadAbsolute = false;
    for (const token of trimmed.split(/\s+/)) {
        const parsed = parseLenientCellRange(token);
        if (!parsed) return undefined;
        ranges.push(parsed.range);
        hadAbsolute ||= parsed.hadAbsolute;
    }
    return { ranges, hadAbsolute };
}

/** 校验来源区域，允许绝对标记，保留调用方持有的引用原文。 */
export function validSourceRef(ref: string): boolean {
    if (!ref.includes('$')) return parseCellRange(ref) !== undefined;
    const relative = ref.replace(/(^|:)\$?([a-zA-Z]+)\$?(\d+)(?=:|$)/g, '$1$2$3');
    return parseCellRange(relative) !== undefined;
}
