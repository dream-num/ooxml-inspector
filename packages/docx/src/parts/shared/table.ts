import type { XmlReader } from '@ooxml-inspector/xml';
import { parseDecimalId, parseTwipsMeasure } from '../../common/xml-attr.js';
import { type BodyBlock, readBlockContainer } from './block.js';
import {
    RANGE_MARKUP_ELEMENTS,
    RUN_LEVEL_ELEMENTS,
    type WordHost,
    invalid,
    isMath,
    optional,
    required,
} from './reader.js';
import { type SdtCell, type SdtRow, readSdt } from './sdt.js';
import {
    type TableCellProperties,
    type TableProperties,
    type TableRowProperties,
    readTableProperties,
    readTableRowProperties,
} from './table-props.js';
import { readSnapshot } from './track-change.js';

/**
 * w:gridCol。无后缀列宽以 1/20 磅计。
 * @public
 */
export interface TableGridColumn {
    readonly w: number | string | undefined;
}

/**
 * w:tblGrid 的显式列序列，不根据单元格推导缺失列。
 * @public
 */
export interface TableGrid {
    readonly tblGridChange?: {
        readonly id: string;
        readonly tblGrid: Omit<TableGrid, 'tblGridChange'>;
    };
    readonly columns: readonly TableGridColumn[];
}

/**
 * w:tc 的属性与直属块，可能包含嵌套表格。
 * @public
 */
export interface TableCell {
    readonly tcPr: TableCellProperties | undefined;
    readonly blocks: readonly BodyBlock[];
}

/**
 * w:tr 的属性与直属单元格。
 * @public
 */
export interface TableRow {
    readonly trPr: TableRowProperties | undefined;
    /** 仅在存在单元格控件时提供，按 index 与 cells 合并可恢复顺序。 */
    readonly sdtCells?: readonly SdtCell[];
    readonly cells: readonly TableCell[];
}

/**
 * w:tbl 的属性、网格与直属行。省略的网格保留为 undefined。
 * @public
 */
export interface Table {
    readonly tblPr: TableProperties;
    readonly tblGrid: TableGrid | undefined;
    /** 仅在存在行控件时提供，按 index 与 rows 合并可恢复顺序。 */
    readonly sdtRows?: readonly SdtRow[];
    readonly rows: readonly TableRow[];
}

const MAX_TABLE_DEPTH = 32;

function readGrid(
    r: XmlReader,
    host: WordHost,
    kind: 'CT_TblGrid' | 'CT_TblGridBase' = 'CT_TblGrid',
): TableGrid {
    const columns: TableGridColumn[] = [];
    let tblGridChange: TableGrid['tblGridChange'];
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns) return;
        if (tblGridChange) invalid(host, `Unexpected <w:${tag.name}> after <w:tblGridChange>`);
        if (tag.name === 'tblGridChange') {
            if (kind === 'CT_TblGridBase') invalid(host, 'Nested <w:tblGridChange>');
            if (tag.attrs().some((attr) => attr.namespace === host.ns && attr.name !== 'id'))
                invalid(host, 'Unexpected attribute on <w:tblGridChange>');
            tblGridChange = {
                id: required(host, tag, 'id', parseDecimalId),
                tblGrid: readSnapshot(r, host, 'tblGrid', () =>
                    readGrid(r, host, 'CT_TblGridBase'),
                ),
            };
        } else if (tag.name === 'gridCol')
            columns.push({ w: optional(host, tag, 'w', parseTwipsMeasure) });
        else invalid(host, `Unexpected <w:${tag.name}> in <w:tblGrid>`);
    });
    return tblGridChange ? { columns, tblGridChange } : { columns };
}

function isWrapperOrMarkup(name: string) {
    return name === 'customXml' || name === 'sdt' || RUN_LEVEL_ELEMENTS.has(name);
}

function readCells(r: XmlReader, host: WordHost, depth: number, inControl = false): TableRow {
    const sdtCells: SdtCell[] = [];
    let hasExceptions = false;
    let trPr: TableRowProperties | undefined;
    let hasContent = false;
    const cells: TableCell[] = [];
    r.readChildren((tag) => {
        if (isMath(host, tag)) {
            hasContent = true;
            return;
        }
        if (tag.namespace !== host.ns) return;
        const name = tag.name;
        if (
            !inControl &&
            name === 'tblPrEx' &&
            !hasExceptions &&
            trPr === undefined &&
            !hasContent
        ) {
            hasExceptions = true;
        } else if (!inControl && name === 'trPr' && trPr === undefined && !hasContent) {
            trPr = readTableRowProperties(r, host);
        } else if (name === 'tc' || isWrapperOrMarkup(name)) {
            hasContent = true;
            if (name === 'tc') cells.push(readBlockContainer(r, host, 'tc', depth));
            else if (name === 'sdt')
                sdtCells.push({
                    index: cells.length + sdtCells.length,
                    ...readSdt(r, host, (nested) => {
                        const { cells, sdtCells } = readCells(r, nested, depth, true);
                        return { cells, ...(sdtCells && { sdtCells }) };
                    }),
                });
        } else invalid(host, `Unexpected <w:${name}> in <w:tr>`);
    });
    return { trPr, cells, ...(sdtCells.length > 0 && { sdtCells }) };
}

/** 只计入沿当前单元格路径进入的表格层数。 */
export function readTable(r: XmlReader, host: WordHost, depth = 1): Table {
    if (depth > MAX_TABLE_DEPTH) invalid(host, `Table nesting exceeds ${MAX_TABLE_DEPTH} levels`);
    const { tblPr, tblGrid, ...content } = readRows(r, host, depth, false);
    if (tblPr === undefined) invalid(host, 'Missing <w:tblPr> in <w:tbl>');
    return { tblPr, tblGrid, ...content };
}

function readRows(
    r: XmlReader,
    host: WordHost,
    depth: number,
    inControl: boolean,
): Omit<Table, 'tblPr'> & { tblPr: TableProperties | undefined } {
    const sdtRows: SdtRow[] = [];
    let tblPr: TableProperties | undefined;
    let tblGrid: TableGrid | undefined;
    let hasContent = false;
    const rows: TableRow[] = [];
    r.readChildren((tag) => {
        if (isMath(host, tag)) {
            hasContent = true;
            return;
        }
        if (tag.namespace !== host.ns) return;
        const name = tag.name;
        // CT_Tbl 在表属性前还允许独立的范围标记序列。
        if (
            !hasContent &&
            tblPr === undefined &&
            tblGrid === undefined &&
            RANGE_MARKUP_ELEMENTS.has(name)
        )
            return;
        if (
            !inControl &&
            name === 'tblPr' &&
            tblPr === undefined &&
            tblGrid === undefined &&
            !hasContent
        ) {
            tblPr = readTableProperties(r, host);
        } else if (!inControl && name === 'tblGrid' && tblGrid === undefined && !hasContent) {
            tblGrid = readGrid(r, host);
        } else if (name === 'tr' || isWrapperOrMarkup(name)) {
            hasContent = true;
            if (name === 'tr') rows.push(readCells(r, host, depth));
            else if (name === 'sdt')
                sdtRows.push({
                    index: rows.length + sdtRows.length,
                    ...readSdt(r, host, (nested) => {
                        const { rows, sdtRows } = readRows(r, nested, depth, true);
                        return { rows, ...(sdtRows && { sdtRows }) };
                    }),
                });
        } else invalid(host, `Unexpected <w:${name}> in <w:tbl>`);
    });
    return { tblPr, tblGrid, rows, ...(sdtRows.length > 0 && { sdtRows }) };
}
