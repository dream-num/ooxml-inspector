import { decodeXstring } from '../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../common/xml-attr.js';
import { XlsxError } from '../errors.js';
import type { XlsxErrorOptions } from '../errors.js';
import { richTextToPlainText } from '../parts/shared/rich-text.js';
import type { Cell } from '../parts/worksheet/index.js';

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
 * Facade 解析后的单元格语义值与缓存状态。
 * @public
 */
export interface ResolvedCellValue {
    readonly value: CellValue;
    readonly valueType: CellValueType;
    /** 区分未缓存公式与缓存空字符串（`t="str"` + `<v/>`）。 */
    readonly hasCachedValue: boolean;
}

/**
 * 基于忠实 Part Model `Cell` 与可选共享字符串表，计算单元格语义值、类型与缓存标志。
 * @public
 */
export function resolveCellValue(
    cell: Cell,
    sharedStrings: readonly string[] = [],
    partPath?: string,
): ResolvedCellValue {
    const cellType = cell.t ?? 'n';
    const rawV = cell.v;
    const hasCachedValue =
        cellType === 'str' ? rawV !== undefined : rawV !== undefined && rawV.length > 0;

    switch (cellType) {
        case 'n': {
            if (rawV === undefined || rawV === '') {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
            const num = parseXmlDouble(rawV);
            if (num === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_VALUE',
                    `Invalid numeric value ${JSON.stringify(rawV)} at ${cell.ref}`,
                    cellErrorOptions(partPath, cell.ref),
                );
            }
            return { value: num, valueType: 'number', hasCachedValue: true };
        }
        case 's': {
            if (rawV === undefined) {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
            const trimmed = rawV.trim();
            if (trimmed === '') {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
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
            return { value: resolved, valueType: 'string', hasCachedValue: true };
        }
        case 'inlineStr': {
            return {
                value: cell.is !== undefined ? richTextToPlainText(cell.is) : '',
                valueType: 'string',
                hasCachedValue,
            };
        }
        case 'str': {
            if (rawV === undefined) {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
            return {
                value: decodeXstring(rawV),
                valueType: 'string',
                hasCachedValue: true,
            };
        }
        case 'b': {
            if (rawV === undefined) {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
            const trimmed = rawV.trim();
            if (trimmed === '') {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
            const parsedBool = parseXmlBoolean(trimmed);
            if (parsedBool === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_VALUE',
                    `Invalid boolean value ${JSON.stringify(trimmed)} at ${cell.ref}`,
                    cellErrorOptions(partPath, cell.ref),
                );
            }
            return { value: parsedBool, valueType: 'boolean', hasCachedValue: true };
        }
        case 'e': {
            if (rawV === undefined || rawV === '') {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
            return { value: rawV, valueType: 'error', hasCachedValue: true };
        }
        case 'd': {
            if (rawV === undefined || rawV === '') {
                return { value: null, valueType: 'empty', hasCachedValue: false };
            }
            return { value: rawV, valueType: 'string', hasCachedValue: true };
        }
    }
}

function cellErrorOptions(partPath: string | undefined, cellRef: string): XlsxErrorOptions {
    return partPath !== undefined ? { path: partPath, cellRef } : { cellRef };
}
