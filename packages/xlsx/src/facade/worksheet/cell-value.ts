import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorOptions } from '../../errors.js';
import type { Cell } from '../../parts/worksheet/index.js';
import { resolveRichTextValue, resolveText } from '../shared/text.js';

/**
 * 单元格值语义分类。
 * @public
 */
export type CellValueType = 'empty' | 'number' | 'string' | 'boolean' | 'error';

/**
 * 单元格标量值（`valueType === 'empty'` 时为 `null`；`valueType === 'error'` 时为错误字符串如 `'#DIV/0!'`）。
 * @public
 */
export type CellValue = number | string | boolean | null;

/**
 * Facade 解析后的单元格语义值与分类。
 * @public
 */
export interface ResolvedCellValue {
    readonly value: CellValue;
    readonly valueType: CellValueType;
}

/**
 * 单元格语义值解析选项。
 * @public
 */
export interface ResolveCellValueOptions {
    /** 仅解析含索引的共享字符串单元格时读取，传入 `FWorkbook.sharedStrings()` 的结果。 */
    readonly sharedStrings?: readonly string[];
    /** 用于错误定位的工作表 Part 路径。 */
    readonly partPath?: string;
    /** 按 1904 日期系统转换 `t="d"`，默认使用 1900 日期系统。 */
    readonly date1904?: boolean;
}

/**
 * 基于 Part Model 计算单元格语义值与类型。
 * 内联文本与字符串缓存按 `xml:space` 处理首尾 XML 空白；`t="d"` 转为 Excel 序列号，
 * 早于日期系统起点的日期返回 `#VALUE!`，非法日期或数字时区偏移抛出 `INVALID_CELL_VALUE`。
 * @public
 */
export function resolveCellValue(
    cell: Cell,
    options: ResolveCellValueOptions = {},
): ResolvedCellValue {
    const { partPath } = options;
    const cellType = cell.t ?? 'n';
    const rawV = cell.v;

    switch (cellType) {
        case 'n': {
            if (rawV === undefined || rawV === '') {
                return { value: null, valueType: 'empty' };
            }
            const num = parseXmlDouble(rawV);
            if (num === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_VALUE',
                    `Invalid numeric value ${JSON.stringify(rawV)} at ${cell.ref}`,
                    cellErrorOptions(partPath, cell.ref),
                );
            }
            return { value: num, valueType: 'number' };
        }
        case 's': {
            if (rawV === undefined) {
                return { value: null, valueType: 'empty' };
            }
            const trimmed = rawV.trim();
            if (trimmed === '') {
                return { value: null, valueType: 'empty' };
            }
            const sharedStrings = options.sharedStrings ?? [];
            const idx = parseUnsignedInt(trimmed);
            if (idx === undefined || idx >= sharedStrings.length) {
                throw new XlsxError(
                    'INVALID_SHARED_STRING_INDEX',
                    `Shared string index ${JSON.stringify(trimmed)} out of bounds (table length ${sharedStrings.length}) at ${cell.ref}`,
                    cellErrorOptions(partPath, cell.ref),
                );
            }
            const resolved = sharedStrings[idx];
            if (resolved === undefined) {
                throw new XlsxError(
                    'INVALID_SHARED_STRING_INDEX',
                    `Missing shared string at index ${idx} for ${cell.ref}`,
                    cellErrorOptions(partPath, cell.ref),
                );
            }
            return { value: resolved, valueType: 'string' };
        }
        case 'inlineStr': {
            return {
                value: cell.is !== undefined ? resolveRichTextValue(cell.is) : '',
                valueType: 'string',
            };
        }
        case 'str': {
            if (rawV === undefined) {
                return { value: null, valueType: 'empty' };
            }
            return {
                value: resolveText(decodeXstring(rawV), cell.vPreserveSpace),
                valueType: 'string',
            };
        }
        case 'b': {
            if (rawV === undefined) {
                return { value: null, valueType: 'empty' };
            }
            const trimmed = rawV.trim();
            if (trimmed === '') {
                return { value: null, valueType: 'empty' };
            }
            const parsedBool = parseXmlBoolean(trimmed);
            if (parsedBool === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_VALUE',
                    `Invalid boolean value ${JSON.stringify(trimmed)} at ${cell.ref}`,
                    cellErrorOptions(partPath, cell.ref),
                );
            }
            return { value: parsedBool, valueType: 'boolean' };
        }
        case 'e': {
            if (rawV === undefined || rawV === '') {
                return { value: null, valueType: 'empty' };
            }
            return { value: rawV, valueType: 'error' };
        }
        case 'd': {
            if (rawV === undefined || rawV === '') {
                return { value: null, valueType: 'empty' };
            }
            const serial = parseDateSerial(rawV, options.date1904 ?? false);
            if (serial === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_VALUE',
                    `Invalid date value ${JSON.stringify(rawV)} at ${cell.ref}`,
                    cellErrorOptions(partPath, cell.ref),
                );
            }
            return serial === '#VALUE!'
                ? { value: serial, valueType: 'error' }
                : { value: serial, valueType: 'number' };
        }
    }
}

const DATE_PATTERN = /^(\d{4})-(\d{2})-(\d{2})(?:T(.+))?$/;
const TIME_PATTERN = /^(\d{2}):(\d{2})(?::(\d{2})(\.\d+)?)?$/;

function parseDateSerial(raw: string, date1904: boolean): number | '#VALUE!' | undefined {
    // Excel 接受 Z 后缀并保留钟面时间，不按运行环境的时区换算。
    const text = raw.endsWith('Z') ? raw.slice(0, -1) : raw;
    const date = DATE_PATTERN.exec(text);
    const time = date ? date[4] : text;
    let fraction = 0;
    if (time !== undefined) {
        const match = TIME_PATTERN.exec(time);
        // 日期时间允许省略秒，纯时间须写到秒。
        if (!match || (!date && match[3] === undefined)) return undefined;
        const hour = Number(match[1]);
        const minute = Number(match[2]);
        const second = Number(match[3] ?? 0);
        const subsecond = Number(match[4] ?? 0);
        if (hour > 24 || minute > 59 || second > 59) return undefined;
        if (hour === 24 && (minute !== 0 || second !== 0 || subsecond !== 0)) return undefined;
        fraction = (hour * 3600 + minute * 60 + second + subsecond) / 86400;
    }
    if (!date) return fraction;

    const year = Number(date[1]);
    const month = Number(date[2]);
    const day = Number(date[3]);
    if (year === 1900 && month === 2 && day === 29) {
        return date1904 ? '#VALUE!' : 60 + fraction;
    }

    // UTC 仅用于公历日差。显式设置完整年份，避免 0–99 映射到 1900–1999。
    const calendar = new Date(0);
    const midnight = calendar.setUTCFullYear(year, month - 1, day);
    if (year === 0 || calendar.getUTCMonth() !== month - 1 || calendar.getUTCDate() !== day) {
        return undefined;
    }
    if (year < (date1904 ? 1904 : 1900)) return '#VALUE!';

    // 1900 系统在 2 月 28 日与 3 月 1 日之间保留序列号 60。
    const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
    const days = (midnight - epoch) / 86400000;
    return days + (!date1904 && days >= 60 ? 1 : 0) + fraction;
}

function cellErrorOptions(partPath: string | undefined, cellRef: string): XlsxErrorOptions {
    return partPath !== undefined ? { path: partPath, cellRef } : { cellRef };
}
