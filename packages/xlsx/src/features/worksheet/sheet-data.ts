import type { XmlNode } from '@ooxml-inspector/xml';

import { formatCellRef, parseCellRef } from '../../common/cell-ref.js';
import { spreadsheetChild, spreadsheetChildren } from '../../common/namespace.js';
import { decodeXstring, extractRichText } from '../../common/text.js';
import {
    parseFiniteNumber,
    parseNonNegativeInt,
    parsePositiveInt,
    parseUnsignedByte,
    parseXmlBoolean,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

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
 * 公式类型（ECMA-376 Part 1 §18.18.6 `ST_CellFormulaType`）。
 * @public
 */
export type FormulaKind = 'normal' | 'shared' | 'array' | 'dataTable';

/**
 * 单元格公式元信息（忠实反映 `<f>` 节点内容，不做共享公式坐标平移）。
 * @public
 */
export interface CellFormula {
    readonly kind: FormulaKind;
    /** 公式文本（不含前导 `=`）；共享公式从属格省略公式文本时为 `undefined`。 */
    readonly text: string | undefined;
    /** 数组或共享公式主格声明的覆盖区域（如 `'C1:C4'`）。 */
    readonly ref: string | undefined;
    /** 共享公式组 0-based 索引（`si` 属性）。 */
    readonly sharedIndex: number | undefined;
    /** 该单元格是否包含缓存值 `<v>`（区分未缓存公式与缓存空字符串 `<v/>`）。 */
    readonly hasCachedValue: boolean;
    /** 对应的底层 `<f>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

/**
 * 工作表中的单个稀疏单元格，同时暴露解析后的语义字段与底层 `<c>` `XmlNode`。
 * @public
 */
export interface Cell {
    /** 大写规范化 A1 坐标（如 `'A1'`）。 */
    readonly ref: string;
    /** 1-based 行号。 */
    readonly row: number;
    /** 1-based 列号。 */
    readonly col: number;
    readonly value: CellValue;
    readonly valueType: CellValueType;
    readonly formula: CellFormula | undefined;
    /** 对应 `styles.xml` `<cellXfs>` 的 0-based 样式索引。 */
    readonly styleIndex: number | undefined;
    /** 对应的底层 `<c>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

/**
 * 工作表 `<sheetData>` 中的单个稀疏行（对应 `<row>`，ECMA-376 Part 1 §18.3.1.73）。
 * @public
 */
export interface Row {
    /** 1-based 行号（对应 XML 属性 `r`，省略时按文档顺序递增）。 */
    readonly row: number;
    /** 列跨度优化提示（XML 属性 `spans`，如 `'1:5'`）。 */
    readonly spans: string | undefined;
    /** 整行默认 `cellXfs` 样式索引（XML 属性 `s`）。 */
    readonly styleIndex: number | undefined;
    readonly customFormat: boolean;
    /** 行高（单位：pt，对应 XML 属性 `ht`）。 */
    readonly height: number | undefined;
    readonly customHeight: boolean;
    readonly hidden: boolean;
    readonly outlineLevel: number;
    readonly collapsed: boolean;
    readonly thickTop: boolean;
    readonly thickBot: boolean;
    /** 该行下按文档顺序排列的稀疏单元格（纯行属性空行时为空数组）。 */
    readonly cells: readonly Cell[];
    /** 对应的底层 `<row>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

export interface ParsedSheetData {
    readonly rows: readonly Row[];
    readonly rowsByIndex: ReadonlyMap<number, Row>;
    readonly cells: readonly Cell[];
    readonly cellsByRef: ReadonlyMap<string, Cell>;
}

/**
 * 解析 `<sheetData>` 元素节点中的全部稀疏行、单元格与公式。
 */
export function parseSheetData(
    sheetDataNode: XmlNode,
    sharedStrings: readonly string[],
    partPath: string,
): ParsedSheetData {
    const rows: Row[] = [];
    const rowsByIndex = new Map<number, Row>();
    const cells: Cell[] = [];
    const cellsByRef = new Map<string, Cell>();

    let currentRow = 0;

    for (const rowNode of spreadsheetChildren(sheetDataNode, 'row')) {
        const rawRow = rowNode.attr('r');
        if (rawRow !== undefined) {
            const parsedRow = parsePositiveInt(rawRow);
            if (parsedRow === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid row index ${JSON.stringify(rawRow)} in ${partPath}`,
                    { path: partPath },
                );
            }
            currentRow = parsedRow;
        } else {
            currentRow += 1;
        }

        const rowCells: Cell[] = [];
        let currentCol = 0;

        for (const cellNode of spreadsheetChildren(rowNode, 'c')) {
            const rawRef = cellNode.attr('r');
            let ref: string;
            let row: number;
            let col: number;

            if (rawRef !== undefined) {
                const parsedRef = parseCellRef(rawRef);
                if (parsedRef === undefined) {
                    throw new XlsxError(
                        'INVALID_CELL_REF',
                        `Invalid cell reference ${JSON.stringify(rawRef)} in ${partPath}`,
                        { path: partPath, cellRef: rawRef },
                    );
                }
                ref = parsedRef.ref;
                row = parsedRef.row;
                col = parsedRef.col;
                currentCol = col;
            } else {
                currentCol += 1;
                row = currentRow;
                col = currentCol;
                ref = formatCellRef(row, col);
            }

            const styleIndex = parseOptionalNonNegativeInt(
                cellNode.attr('s'),
                'style index',
                partPath,
                ref,
            );

            const fNode = spreadsheetChild(cellNode, 'f');
            const vNode = spreadsheetChild(cellNode, 'v');
            const isNode = spreadsheetChild(cellNode, 'is');
            const rawType = cellNode.attr('t') ?? 'n';

            const { value, valueType } = parseCellValue(
                rawType,
                vNode,
                isNode,
                sharedStrings,
                partPath,
                ref,
            );

            const formula =
                fNode !== undefined
                    ? parseCellFormula(fNode, rawType, vNode, partPath, ref)
                    : undefined;

            const cell: Cell = {
                ref,
                row,
                col,
                value,
                valueType,
                formula,
                styleIndex,
                rawXml: cellNode,
            };

            rowCells.push(cell);
            cells.push(cell);
            cellsByRef.set(ref, cell);
        }

        const rowObj = parseRowAttributes(rowNode, currentRow, rowCells, partPath);
        rows.push(rowObj);
        rowsByIndex.set(currentRow, rowObj);
    }

    return { rows, rowsByIndex, cells, cellsByRef };
}

function parseRowAttributes(
    rowNode: XmlNode,
    rowIndex: number,
    rowCells: readonly Cell[],
    partPath: string,
): Row {
    const rawStyle = rowNode.attr('s');
    let styleIndex: number | undefined;
    if (rawStyle !== undefined) {
        const parsed = parseNonNegativeInt(rawStyle);
        if (parsed === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid row style index ${JSON.stringify(rawStyle)} on row ${rowIndex} in ${partPath}`,
                { path: partPath },
            );
        }
        styleIndex = parsed;
    }

    const rawHeight = rowNode.attr('ht');
    let height: number | undefined;
    if (rawHeight !== undefined) {
        const parsed = parseFiniteNumber(rawHeight);
        if (parsed === undefined || parsed < 0) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid row height ${JSON.stringify(rawHeight)} on row ${rowIndex} in ${partPath}`,
                { path: partPath },
            );
        }
        height = parsed;
    }

    const rawOutline = rowNode.attr('outlineLevel');
    let outlineLevel = 0;
    if (rawOutline !== undefined) {
        const parsed = parseUnsignedByte(rawOutline);
        if (parsed === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid outlineLevel ${JSON.stringify(rawOutline)} on row ${rowIndex} in ${partPath}`,
                { path: partPath },
            );
        }
        outlineLevel = parsed;
    }

    return {
        row: rowIndex,
        spans: rowNode.attr('spans'),
        styleIndex,
        customFormat: parseRowBool(
            rowNode.attr('customFormat'),
            'customFormat',
            rowIndex,
            partPath,
        ),
        height,
        customHeight: parseRowBool(
            rowNode.attr('customHeight'),
            'customHeight',
            rowIndex,
            partPath,
        ),
        hidden: parseRowBool(rowNode.attr('hidden'), 'hidden', rowIndex, partPath),
        outlineLevel,
        collapsed: parseRowBool(rowNode.attr('collapsed'), 'collapsed', rowIndex, partPath),
        thickTop: parseRowBool(rowNode.attr('thickTop'), 'thickTop', rowIndex, partPath),
        thickBot: parseRowBool(rowNode.attr('thickBot'), 'thickBot', rowIndex, partPath),
        cells: rowCells,
        rawXml: rowNode,
    };
}

function parseRowBool(
    raw: string | undefined,
    attrName: string,
    rowIndex: number,
    partPath: string,
): boolean {
    if (raw === undefined) {
        return false;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on row ${rowIndex} in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseCellValue(
    rawType: string,
    vNode: XmlNode | undefined,
    isNode: XmlNode | undefined,
    sharedStrings: readonly string[],
    partPath: string,
    cellRef: string,
): { value: CellValue; valueType: CellValueType } {
    switch (rawType) {
        case 'n': {
            if (vNode === undefined) {
                return { value: null, valueType: 'empty' };
            }
            const rawText = vNode.text();
            if (rawText === '') {
                return { value: null, valueType: 'empty' };
            }
            const num = parseFiniteNumber(rawText);
            if (num === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_VALUE',
                    `Invalid numeric value ${JSON.stringify(rawText)} at ${cellRef}`,
                    { path: partPath, cellRef },
                );
            }
            return { value: num, valueType: 'number' };
        }
        case 's': {
            if (vNode === undefined) {
                return { value: null, valueType: 'empty' };
            }
            const rawIdx = vNode.text().trim();
            if (rawIdx === '') {
                return { value: null, valueType: 'empty' };
            }
            const idx = parseNonNegativeInt(rawIdx);
            if (idx === undefined || idx >= sharedStrings.length) {
                throw new XlsxError(
                    'INVALID_SHARED_STRING_INDEX',
                    `Shared string index ${JSON.stringify(rawIdx)} out of bounds (table length ${sharedStrings.length}) at ${cellRef}`,
                    { path: partPath, cellRef },
                );
            }
            const resolved = sharedStrings[idx];
            if (resolved === undefined) {
                throw new XlsxError(
                    'INVALID_SHARED_STRING_INDEX',
                    `Missing shared string at index ${idx} for ${cellRef}`,
                    { path: partPath, cellRef },
                );
            }
            return { value: resolved, valueType: 'string' };
        }
        case 'inlineStr': {
            return {
                value: isNode !== undefined ? extractRichText(isNode) : '',
                valueType: 'string',
            };
        }
        case 'str': {
            if (vNode === undefined) {
                return { value: null, valueType: 'empty' };
            }
            return { value: decodeXstring(vNode.text()), valueType: 'string' };
        }
        case 'b': {
            if (vNode === undefined) {
                return { value: null, valueType: 'empty' };
            }
            const rawBool = vNode.text().trim();
            if (rawBool === '') {
                return { value: null, valueType: 'empty' };
            }
            const parsedBool = parseXmlBoolean(rawBool);
            if (parsedBool === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_VALUE',
                    `Invalid boolean value ${JSON.stringify(rawBool)} at ${cellRef}`,
                    { path: partPath, cellRef },
                );
            }
            return { value: parsedBool, valueType: 'boolean' };
        }
        case 'e': {
            if (vNode === undefined) {
                return { value: null, valueType: 'empty' };
            }
            const rawErr = vNode.text();
            if (rawErr === '') {
                return { value: null, valueType: 'empty' };
            }
            return { value: rawErr, valueType: 'error' };
        }
        case 'd': {
            if (vNode === undefined) {
                return { value: null, valueType: 'empty' };
            }
            const rawDate = vNode.text();
            if (rawDate === '') {
                return { value: null, valueType: 'empty' };
            }
            return { value: rawDate, valueType: 'string' };
        }
        default:
            throw new XlsxError(
                'INVALID_CELL_VALUE',
                `Unsupported cell type ${JSON.stringify(rawType)} at ${cellRef}`,
                { path: partPath, cellRef },
            );
    }
}

function parseCellFormula(
    fNode: XmlNode,
    rawCellType: string,
    vNode: XmlNode | undefined,
    partPath: string,
    cellRef: string,
): CellFormula {
    const rawKind = fNode.attr('t') ?? 'normal';
    if (
        rawKind !== 'normal' &&
        rawKind !== 'shared' &&
        rawKind !== 'array' &&
        rawKind !== 'dataTable'
    ) {
        throw new XlsxError(
            'INVALID_CELL_VALUE',
            `Invalid formula type ${JSON.stringify(rawKind)} at ${cellRef}`,
            { path: partPath, cellRef },
        );
    }

    const sharedIndex = parseOptionalNonNegativeInt(
        fNode.attr('si'),
        'shared formula index',
        partPath,
        cellRef,
    );

    const rawText = fNode.text();
    const hasCachedValue =
        rawCellType === 'str'
            ? vNode !== undefined
            : vNode !== undefined && vNode.text().length > 0;

    return {
        kind: rawKind,
        text: rawText.length > 0 ? rawText : undefined,
        ref: fNode.attr('ref'),
        sharedIndex,
        hasCachedValue,
        rawXml: fNode,
    };
}

function parseOptionalNonNegativeInt(
    raw: string | undefined,
    label: string,
    partPath: string,
    cellRef: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseNonNegativeInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_CELL_VALUE',
            `Invalid ${label} ${JSON.stringify(raw)} at ${cellRef}`,
            { path: partPath, cellRef },
        );
    }
    return parsed;
}
