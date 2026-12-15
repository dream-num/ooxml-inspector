import type { XmlDocument } from '@ooxml-inspector/xml';

import { isSpreadsheetNode, isSpreadsheetNs } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { parseCols } from './cols.js';
import type { Col } from './cols.js';
import { parseDimension } from './dimension.js';
import type { SheetDimension } from './dimension.js';
import { parseMergeCells } from './merge-cells.js';
import type { MergeCell } from './merge-cells.js';
import { parseSheetData } from './sheet-data.js';
import type { Row } from './sheet-data.js';
import { parseSheetFormatPr } from './sheet-format-pr.js';
import type { SheetFormatPr } from './sheet-format-pr.js';

export type { Col } from './cols.js';
export type { SheetDimension } from './dimension.js';
export type { MergeCell } from './merge-cells.js';
export type {
    Cell,
    CellFormula,
    CellValue,
    CellValueType,
    FormulaKind,
    Row,
} from './sheet-data.js';
export type { SheetFormatPr } from './sheet-format-pr.js';

export interface ParsedWorksheet {
    readonly dimension: SheetDimension | undefined;
    readonly sheetFormatPr: SheetFormatPr | undefined;
    readonly cols: readonly Col[];
    readonly rows: ReadonlyMap<number, Row>;
    readonly mergeCells: readonly MergeCell[];
}

/**
 * 单遍遍历 `<worksheet>` 子元素并分发到对应 OOXML 子模块解析器。
 */
export function parseWorksheet(
    doc: XmlDocument,
    sharedStrings: readonly string[],
    partPath: string,
): ParsedWorksheet {
    if (!isSpreadsheetNode(doc.root, 'worksheet')) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Expected root element <worksheet> in ${partPath}, got <${doc.root.name}>`,
            { path: partPath },
        );
    }

    let dimension: SheetDimension | undefined;
    let sheetFormatPr: SheetFormatPr | undefined;
    const cols: Col[] = [];
    let mergeCells: readonly MergeCell[] | undefined;
    let rows: ReadonlyMap<number, Row> | undefined;

    doc.root.forEachChild((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }

        switch (child.name) {
            case 'dimension':
                dimension ??= parseDimension(child, partPath);
                break;
            case 'sheetFormatPr':
                sheetFormatPr ??= parseSheetFormatPr(child, partPath);
                break;
            case 'cols':
                cols.push(...parseCols(child, partPath));
                break;
            case 'sheetData':
                rows ??= parseSheetData(child, sharedStrings, partPath);
                break;
            case 'mergeCells':
                mergeCells ??= parseMergeCells(child, partPath);
                break;
        }
    });

    return {
        dimension,
        sheetFormatPr,
        cols,
        rows: rows ?? new Map<number, Row>(),
        mergeCells: mergeCells ?? [],
    };
}
