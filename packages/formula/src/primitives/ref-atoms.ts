import { DEFAULT_MAX_COL, DEFAULT_MAX_ROW } from './constants.js';

/** 解析后的 A1 单格坐标原子。 */
export interface ParsedCellAtom {
    readonly col: number;
    readonly row: number;
    readonly colAbs: boolean;
    readonly rowAbs: boolean;
}

/** 解析后的 A1 行引用原子。 */
export interface ParsedRowAtom {
    readonly row: number;
    readonly abs: boolean;
}

/** 解析后的 A1 列引用原子。 */
export interface ParsedColAtom {
    readonly col: number;
    readonly abs: boolean;
}

/** 将纯 ASCII 列字母解析为 1-based 列号（不限大小写）；非法或超出 `maxCol` 返回 `undefined`。 */
export function parseColIndex(letters: string, maxCol = DEFAULT_MAX_COL): number | undefined {
    const len = letters.length;
    if (len === 0) {
        return undefined;
    }
    let col = 0;
    for (let i = 0; i < len; i++) {
        const ch = letters.charCodeAt(i);
        if (ch >= 65 && ch <= 90) {
            col = col * 26 + (ch - 64);
        } else if (ch >= 97 && ch <= 122) {
            col = col * 26 + (ch - 96);
        } else {
            return undefined;
        }
        if (col > maxCol || !Number.isSafeInteger(col)) {
            return undefined;
        }
    }
    return col;
}

/** 将 1-based 列号格式化为大写 ASCII 列字母（如 `1` -> `'A'`、`16384` -> `'XFD'`）。 */
export function formatColLetters(col: number): string {
    if (!Number.isSafeInteger(col) || col < 1) {
        throw new RangeError(`Column index must be a positive safe integer, got ${String(col)}`);
    }
    let remaining = col;
    let out = '';
    while (remaining > 0) {
        const rem = (remaining - 1) % 26;
        out = String.fromCharCode(65 + rem) + out;
        remaining = Math.floor((remaining - 1) / 26);
    }
    return out;
}

/** 将纯正整数字符串（禁止前导 `'0'`）解析为 1-based 行号；非法或超出 `maxRow` 返回 `undefined`。 */
export function parseRowNumber(digits: string, maxRow = DEFAULT_MAX_ROW): number | undefined {
    const len = digits.length;
    if (len === 0) {
        return undefined;
    }
    const first = digits.charCodeAt(0);
    if (first < 49 || first > 57) {
        return undefined;
    }
    let row = first - 48;
    for (let i = 1; i < len; i++) {
        const ch = digits.charCodeAt(i);
        if (ch < 48 || ch > 57) {
            return undefined;
        }
        row = row * 10 + (ch - 48);
        if (row > maxRow || !Number.isSafeInteger(row)) {
            return undefined;
        }
    }
    return row <= maxRow ? row : undefined;
}

/**
 * 解析带可选 `$` 的 A1 单格坐标（如 `A1`、`$A1`、`A$1`、`$A$1`）。
 * 形态非法或超出 `maxRow`/`maxCol` 时返回 `undefined`。
 */
export function parseCellAtom(
    raw: string,
    maxRow = DEFAULT_MAX_ROW,
    maxCol = DEFAULT_MAX_COL,
): ParsedCellAtom | undefined {
    const len = raw.length;
    if (len < 2) {
        return undefined;
    }
    let i = 0;
    let colAbs = false;
    if (raw.charCodeAt(i) === 36) {
        colAbs = true;
        i += 1;
    }
    const colStart = i;
    while (i < len) {
        const ch = raw.charCodeAt(i);
        if ((ch >= 65 && ch <= 90) || (ch >= 97 && ch <= 122)) {
            i += 1;
        } else {
            break;
        }
    }
    if (i === colStart || i === len) {
        return undefined;
    }
    const col = parseColIndex(raw.slice(colStart, i), maxCol);
    if (col === undefined) {
        return undefined;
    }

    let rowAbs = false;
    if (raw.charCodeAt(i) === 36) {
        rowAbs = true;
        i += 1;
    }
    if (i === len) {
        return undefined;
    }
    const row = parseRowNumber(raw.slice(i), maxRow);
    if (row === undefined) {
        return undefined;
    }

    return { col, row, colAbs, rowAbs };
}

/** 解析带可选 `$` 的行引用原子（如 `1`、`$1048576`）。 */
export function parseRowAtom(raw: string, maxRow = DEFAULT_MAX_ROW): ParsedRowAtom | undefined {
    if (raw.length === 0) {
        return undefined;
    }
    const abs = raw.charCodeAt(0) === 36;
    const digits = abs ? raw.slice(1) : raw;
    const row = parseRowNumber(digits, maxRow);
    if (row === undefined) {
        return undefined;
    }
    return { row, abs };
}

/** 解析带可选 `$` 的列引用原子（如 `A`、`$XFD`）。 */
export function parseColAtom(raw: string, maxCol = DEFAULT_MAX_COL): ParsedColAtom | undefined {
    if (raw.length === 0) {
        return undefined;
    }
    const abs = raw.charCodeAt(0) === 36;
    const letters = abs ? raw.slice(1) : raw;
    const col = parseColIndex(letters, maxCol);
    if (col === undefined) {
        return undefined;
    }
    return { col, abs };
}

/** 格式化 A1 单格坐标为大写列字母并保留 `$` 标记。 */
export function formatCellAtom(atom: ParsedCellAtom): string {
    return `${atom.colAbs ? '$' : ''}${formatColLetters(atom.col)}${atom.rowAbs ? '$' : ''}${atom.row}`;
}

/** 格式化行引用原子并保留 `$` 标记。 */
export function formatRowAtom(atom: ParsedRowAtom): string {
    return `${atom.abs ? '$' : ''}${atom.row}`;
}

/** 格式化列引用原子为大写列字母并保留 `$` 标记。 */
export function formatColAtom(atom: ParsedColAtom): string {
    return `${atom.abs ? '$' : ''}${formatColLetters(atom.col)}`;
}

/** 偏移越界处理策略：`ref` 返回 `undefined` 供上层坍缩为 `#REF!`；`wrap` 按网格尺寸取模回绕。 */
export type ShiftOverflowMode = 'ref' | 'wrap';

function wrapOneBased(coord: number, offset: number, max: number): number {
    const mod = offset % max;
    const delta = mod < 0 ? mod + max : mod;
    const zero = coord - 1;
    return (zero >= max - delta ? zero - (max - delta) : zero + delta) + 1;
}

/** 按偏移量平移 A1 单格坐标；`overflow === 'ref'` 时越界返回 `undefined`，`'wrap'` 时按网格取模回绕。 */
export function shiftCellAtom(
    atom: ParsedCellAtom,
    rowOffset: number,
    colOffset: number,
    maxRow = DEFAULT_MAX_ROW,
    maxCol = DEFAULT_MAX_COL,
    overflow: ShiftOverflowMode = 'ref',
): ParsedCellAtom | undefined {
    let nextRow: number;
    if (atom.rowAbs) {
        nextRow = atom.row;
    } else if (overflow === 'wrap') {
        nextRow = wrapOneBased(atom.row, rowOffset, maxRow);
    } else {
        if (rowOffset < 1 - atom.row || rowOffset > maxRow - atom.row) {
            return undefined;
        }
        nextRow = atom.row + rowOffset;
    }

    let nextCol: number;
    if (atom.colAbs) {
        nextCol = atom.col;
    } else if (overflow === 'wrap') {
        nextCol = wrapOneBased(atom.col, colOffset, maxCol);
    } else {
        if (colOffset < 1 - atom.col || colOffset > maxCol - atom.col) {
            return undefined;
        }
        nextCol = atom.col + colOffset;
    }

    if (nextRow < 1 || nextRow > maxRow || nextCol < 1 || nextCol > maxCol) {
        return undefined;
    }
    return {
        col: nextCol,
        row: nextRow,
        colAbs: atom.colAbs,
        rowAbs: atom.rowAbs,
    };
}

/** 按偏移量平移行引用原子；`overflow === 'ref'` 时越界返回 `undefined`，`'wrap'` 时按 `maxRow` 取模回绕。 */
export function shiftRowAtom(
    atom: ParsedRowAtom,
    rowOffset: number,
    maxRow = DEFAULT_MAX_ROW,
    overflow: ShiftOverflowMode = 'ref',
): ParsedRowAtom | undefined {
    let nextRow: number;
    if (atom.abs) {
        nextRow = atom.row;
    } else if (overflow === 'wrap') {
        nextRow = wrapOneBased(atom.row, rowOffset, maxRow);
    } else {
        if (rowOffset < 1 - atom.row || rowOffset > maxRow - atom.row) {
            return undefined;
        }
        nextRow = atom.row + rowOffset;
    }
    if (nextRow < 1 || nextRow > maxRow) {
        return undefined;
    }
    return { row: nextRow, abs: atom.abs };
}

/** 按偏移量平移列引用原子；`overflow === 'ref'` 时越界返回 `undefined`，`'wrap'` 时按 `maxCol` 取模回绕。 */
export function shiftColAtom(
    atom: ParsedColAtom,
    colOffset: number,
    maxCol = DEFAULT_MAX_COL,
    overflow: ShiftOverflowMode = 'ref',
): ParsedColAtom | undefined {
    let nextCol: number;
    if (atom.abs) {
        nextCol = atom.col;
    } else if (overflow === 'wrap') {
        nextCol = wrapOneBased(atom.col, colOffset, maxCol);
    } else {
        if (colOffset < 1 - atom.col || colOffset > maxCol - atom.col) {
            return undefined;
        }
        nextCol = atom.col + colOffset;
    }
    if (nextCol < 1 || nextCol > maxCol) {
        return undefined;
    }
    return { col: nextCol, abs: atom.abs };
}
