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
 * 基于忠实 Part Model `Cell` 与可选共享字符串表，计算单元格语义值与类型。
 * 内联文本与字符串缓存按 `xml:space` 处理首尾 XML 空白。共享字符串传入 `FWorkbook.sharedStrings()` 的结果。
 * @public
 */
export function resolveCellValue(
    cell: Cell,
    sharedStrings: readonly string[] = [],
    partPath?: string,
): ResolvedCellValue {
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
            return { value: rawV, valueType: 'string' };
        }
    }
}

function cellErrorOptions(partPath: string | undefined, cellRef: string): XlsxErrorOptions {
    return partPath !== undefined ? { path: partPath, cellRef } : { cellRef };
}
