import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { formatCellRef, parseCellRange, parseCellRef } from '../../common/cell-ref.js';
import { X14AC, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseOutlineLevel,
    parsePositiveUnsignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
    xmlSpace,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readWithExtLst } from '../shared/ext-lst.js';
import { readRichText } from '../shared/rich-text.js';
import type { RichText } from '../shared/rich-text.js';

/**
 * 单元格原始 XML 类型枚举（ECMA-376 Part 1 §18.18.11 `ST_CellType`）。
 * @public
 */
export type CellType = 'b' | 'd' | 'e' | 'inlineStr' | 'n' | 's' | 'str';

/**
 * 公式原始 XML 类型枚举（ECMA-376 Part 1 §18.18.6 `ST_CellFormulaType`）。
 * @public
 */
export type FormulaType = 'normal' | 'shared' | 'array' | 'dataTable';

/**
 * `<f>` 单元格公式忠实模型（ECMA-376 Part 1 §18.3.1.40）。
 * @public
 */
export interface CellFormula {
    readonly t: FormulaType | undefined;
    readonly ref: string | undefined;
    readonly si: number | undefined;
    readonly aca: boolean | undefined;
    readonly ca: boolean | undefined;
    readonly bx: boolean | undefined;
    readonly dt2D: boolean | undefined;
    readonly dtr: boolean | undefined;
    readonly del1: boolean | undefined;
    readonly del2: boolean | undefined;
    readonly r1: string | undefined;
    readonly r2: string | undefined;
    /** 解码后的公式原文（保留前导 `=`）；空元素或共享公式从属格省略正文时为 `undefined`。 */
    readonly text: string | undefined;
}

/**
 * `<c>` 稀疏单元格忠实模型（ECMA-376 Part 1 §18.3.1.4）。
 * @public
 */
export interface Cell {
    /** 大写规范化 A1 坐标（如 `'A1'`）。 */
    readonly ref: string;
    /** 1-based 行号。 */
    readonly row: number;
    /** 1-based 列号。 */
    readonly col: number;
    readonly t: CellType | undefined;
    readonly s: number | undefined;
    readonly cm: number | undefined;
    readonly vm: number | undefined;
    readonly ph: boolean | undefined;
    /** 原始 `<v>` 文本；省略 `<v>` 时为 `undefined`，自闭合 `<v/>` 或空 `<v></v>` 为 `''`。 */
    readonly v: string | undefined;
    /** `<v>` 生效的 `xml:space`（含继承）。`preserve` 为 `true`，`default` 为 `false`，无 `<v>` 或无生效声明时省略。 */
    readonly vPreserveSpace?: boolean;
    /** `<is>` 忠实富文本模型（省略 `<is>` 时为 `undefined`）。 */
    readonly is: RichText | undefined;
    readonly f: CellFormula | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * `<row>` 稀疏行忠实模型（ECMA-376 Part 1 §18.3.1.73）。
 * @public
 */
export interface Row {
    /** 1-based 行号（对应 XML 属性 `r`，省略时按文档顺序递增）。 */
    readonly row: number;
    readonly spans: string | undefined;
    readonly s: number | undefined;
    readonly customFormat: boolean | undefined;
    readonly ht: number | undefined;
    /** 本行声明的 `x14ac:dyDescent`（像素），省略时不继承工作表的值。 */
    readonly dyDescent: number | undefined;
    readonly customHeight: boolean | undefined;
    readonly hidden: boolean | undefined;
    readonly outlineLevel: number | undefined;
    readonly collapsed: boolean | undefined;
    readonly thickTop: boolean | undefined;
    readonly thickBot: boolean | undefined;
    readonly ph: boolean | undefined;
    /** 该行内的稀疏单元格映射（按 1-based 列号索引，保留文档顺序；纯行属性空行时为空 Map）。 */
    readonly cells: ReadonlyMap<number, Cell>;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 流式读取 `<sheetData>` 为按 1-based 行号索引的稀疏行 `Map`（保留文档顺序）。
 */
export function readSheetData(
    r: XmlReader,
    ctx: PartParseContext,
    sheetDataSpace: boolean | undefined,
): ReadonlyMap<number, Row> {
    const partPath = ctx.path;
    const rows = new Map<number, Row>();
    const rowCellsByRow = new Map<number, Map<number, Cell>>();
    let currentRow = 0;

    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'row')) {
            return;
        }
        const rawRow = child.attr('r');
        if (rawRow !== undefined) {
            const parsedRow = parsePositiveUnsignedInt(rawRow);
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

        let rowCells = rowCellsByRow.get(currentRow);
        if (rowCells === undefined) {
            rowCells = new Map<number, Cell>();
            rowCellsByRow.set(currentRow, rowCells);
        }

        const row = readRow(r, child, currentRow, rowCells, ctx, xmlSpace(child, sheetDataSpace));
        rows.set(currentRow, row);
    });

    return rows;
}

function readRow(
    r: XmlReader,
    tag: XmlStartTag,
    rowIndex: number,
    rowCells: Map<number, Cell>,
    ctx: PartParseContext,
    rowSpace: boolean | undefined,
): Row {
    const partPath = ctx.path;
    let currentCol = 0;

    const extLst = readWithExtLst(r, partPath, 'INVALID_WORKSHEET', tag, (cellTag) => {
        if (cellTag.name !== 'c') {
            return;
        }
        const cell = readCell(r, cellTag, rowIndex, currentCol, ctx, xmlSpace(cellTag, rowSpace));
        currentCol = cell.col;
        rowCells.set(cell.col, cell);
    });

    const rawStyle = tag.attr('s');
    let s: number | undefined;
    if (rawStyle !== undefined) {
        s = parseUnsignedInt(rawStyle);
        if (s === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid row style index ${JSON.stringify(rawStyle)} on row ${rowIndex} in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const rawHeight = tag.attr('ht');
    let ht: number | undefined;
    if (rawHeight !== undefined) {
        const parsed = parseXmlDouble(rawHeight);
        if (parsed === undefined || parsed < 0) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid row height ${JSON.stringify(rawHeight)} on row ${rowIndex} in ${partPath}`,
                { path: partPath },
            );
        }
        ht = parsed;
    }

    const rawDyDescent = tag.attr('dyDescent', X14AC);
    let dyDescent: number | undefined;
    if (rawDyDescent !== undefined) {
        dyDescent = parseXmlDouble(rawDyDescent);
        if (dyDescent === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid x14ac:dyDescent ${JSON.stringify(rawDyDescent)} on row ${rowIndex} in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const rawOutline = tag.attr('outlineLevel');
    let outlineLevel: number | undefined;
    if (rawOutline !== undefined) {
        outlineLevel = parseOutlineLevel(rawOutline);
        if (outlineLevel === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid outlineLevel ${JSON.stringify(rawOutline)} on row ${rowIndex} in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return {
        row: rowIndex,
        spans: tag.attr('spans'),
        s,
        customFormat: parseOptionalRowBool(
            tag.attr('customFormat'),
            'customFormat',
            rowIndex,
            partPath,
        ),
        ht,
        dyDescent,
        customHeight: parseOptionalRowBool(
            tag.attr('customHeight'),
            'customHeight',
            rowIndex,
            partPath,
        ),
        hidden: parseOptionalRowBool(tag.attr('hidden'), 'hidden', rowIndex, partPath),
        outlineLevel,
        collapsed: parseOptionalRowBool(tag.attr('collapsed'), 'collapsed', rowIndex, partPath),
        thickTop: parseOptionalRowBool(tag.attr('thickTop'), 'thickTop', rowIndex, partPath),
        thickBot: parseOptionalRowBool(tag.attr('thickBot'), 'thickBot', rowIndex, partPath),
        ph: parseOptionalRowBool(tag.attr('ph'), 'ph', rowIndex, partPath),
        cells: rowCells,
        extLst,
    };
}

function readCell(
    r: XmlReader,
    tag: XmlStartTag,
    rowIndex: number,
    prevColIndex: number,
    ctx: PartParseContext,
    cellSpace: boolean | undefined,
): Cell {
    const partPath = ctx.path;
    const rawRef = tag.attr('r');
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
        if (parsedRef.row !== rowIndex) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Cell reference ${JSON.stringify(rawRef)} does not match containing row ${rowIndex} in ${partPath}`,
                { path: partPath, cellRef: rawRef },
            );
        }
        ref = parsedRef.ref;
        row = parsedRef.row;
        col = parsedRef.col;
    } else {
        row = rowIndex;
        col = prevColIndex + 1;
        ref = formatCellRef(row, col);
    }

    const rawType = tag.attr('t');
    let t: CellType | undefined;
    if (rawType !== undefined) {
        if (
            rawType !== 'b' &&
            rawType !== 'd' &&
            rawType !== 'e' &&
            rawType !== 'inlineStr' &&
            rawType !== 'n' &&
            rawType !== 's' &&
            rawType !== 'str'
        ) {
            throw new XlsxError(
                'INVALID_CELL_VALUE',
                `Unsupported cell type ${JSON.stringify(rawType)} at ${ref}`,
                { path: partPath, cellRef: ref },
            );
        }
        t = rawType;
    }

    const s = parseOptionalCellUnsignedInt(tag.attr('s'), 'style index', partPath, ref);
    const cm = parseOptionalCellUnsignedInt(tag.attr('cm'), 'cell metadata index', partPath, ref);
    const vm = parseOptionalCellUnsignedInt(tag.attr('vm'), 'value metadata index', partPath, ref);
    const ph = parseOptionalCellBool(tag.attr('ph'), 'ph', partPath, ref);

    let v: string | undefined;
    let vPreserveSpace: boolean | undefined;
    let is: RichText | undefined;
    let f: CellFormula | undefined;

    const extLst = readWithExtLst(r, partPath, 'INVALID_WORKSHEET', tag, (child) => {
        if (child.name === 'v') {
            if (v !== undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Duplicate <v> element in cell ${ref} of ${partPath}`,
                    { path: partPath, cellRef: ref },
                );
            }
            vPreserveSpace = xmlSpace(child, cellSpace);
            v = r.readText();
        } else if (child.name === 'is') {
            if (is !== undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Duplicate <is> element in cell ${ref} of ${partPath}`,
                    { path: partPath, cellRef: ref },
                );
            }
            is = readRichText(r, partPath, 'INVALID_WORKSHEET', ref, xmlSpace(child, cellSpace));
        } else if (child.name === 'f') {
            if (f !== undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Duplicate <f> element in cell ${ref} of ${partPath}`,
                    { path: partPath, cellRef: ref },
                );
            }
            f = readFormula(r, child, ctx, ref);
        }
    });

    return {
        ref,
        row,
        col,
        t,
        s,
        cm,
        vm,
        ph,
        v,
        ...(vPreserveSpace !== undefined && { vPreserveSpace }),
        is,
        f,
        extLst,
    };
}

function readFormula(
    r: XmlReader,
    tag: XmlStartTag,
    ctx: PartParseContext,
    cellRef: string,
): CellFormula {
    const partPath = ctx.path;
    const rawType = tag.attr('t');
    let t: FormulaType | undefined;
    if (rawType !== undefined) {
        if (
            rawType !== 'normal' &&
            rawType !== 'shared' &&
            rawType !== 'array' &&
            rawType !== 'dataTable'
        ) {
            throw new XlsxError(
                'INVALID_CELL_VALUE',
                `Invalid formula type ${JSON.stringify(rawType)} at ${cellRef}`,
                { path: partPath, cellRef },
            );
        }
        t = rawType;
    }

    const si = parseOptionalCellUnsignedInt(
        tag.attr('si'),
        'shared formula index',
        partPath,
        cellRef,
    );
    const aca = parseOptionalCellBool(tag.attr('aca'), 'aca', partPath, cellRef);
    const ca = parseOptionalCellBool(tag.attr('ca'), 'ca', partPath, cellRef);
    const bx = parseOptionalCellBool(tag.attr('bx'), 'bx', partPath, cellRef);
    const dt2D = parseOptionalCellBool(tag.attr('dt2D'), 'dt2D', partPath, cellRef);
    const dtr = parseOptionalCellBool(tag.attr('dtr'), 'dtr', partPath, cellRef);
    const del1 = parseOptionalCellBool(tag.attr('del1'), 'del1', partPath, cellRef);
    const del2 = parseOptionalCellBool(tag.attr('del2'), 'del2', partPath, cellRef);
    const ref = tag.attr('ref');
    if (ref !== undefined && parseCellRange(ref) === undefined) {
        throw new XlsxError(
            'INVALID_CELL_VALUE',
            `Invalid formula ref ${JSON.stringify(ref)} at ${cellRef}`,
            { path: partPath, cellRef },
        );
    }

    const r1 = tag.attr('r1');
    if (r1 !== undefined && parseCellRef(r1) === undefined) {
        throw new XlsxError(
            'INVALID_CELL_VALUE',
            `Invalid formula r1 ${JSON.stringify(r1)} at ${cellRef}`,
            { path: partPath, cellRef },
        );
    }

    const r2 = tag.attr('r2');
    if (r2 !== undefined && parseCellRef(r2) === undefined) {
        throw new XlsxError(
            'INVALID_CELL_VALUE',
            `Invalid formula r2 ${JSON.stringify(r2)} at ${cellRef}`,
            { path: partPath, cellRef },
        );
    }

    const rawText = r.readText();
    const text = rawText.length > 0 ? decodeXstring(rawText) : undefined;
    if (text !== undefined && /^ *=/.test(text)) {
        ctx.warn('INVALID_VALUE', `Leading equals sign in <f> at ${cellRef} in ${partPath}`, {
            element: 'f',
            rawValue: text,
        });
    }

    return {
        t,
        ref,
        si,
        aca,
        ca,
        bx,
        dt2D,
        dtr,
        del1,
        del2,
        r1,
        r2,
        text,
    };
}

function parseOptionalRowBool(
    raw: string | undefined,
    attrName: string,
    rowIndex: number,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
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

function parseOptionalCellUnsignedInt(
    raw: string | undefined,
    label: string,
    partPath: string,
    cellRef: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_CELL_VALUE',
            `Invalid ${label} ${JSON.stringify(raw)} at ${cellRef}`,
            { path: partPath, cellRef },
        );
    }
    return parsed;
}

function parseOptionalCellBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
    cellRef: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_CELL_VALUE',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} at ${cellRef}`,
            { path: partPath, cellRef },
        );
    }
    return parsed;
}
