import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { createLazyRawXml } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import { readCols } from './cols.js';
import type { Col } from './cols.js';
import { readDimension } from './dimension.js';
import type { SheetDimension } from './dimension.js';
import { readMergeCells } from './merge-cells.js';
import type { MergeCell } from './merge-cells.js';
import { readSheetData } from './sheet-data.js';
import type { Row } from './sheet-data.js';
import { readSheetFormatPr } from './sheet-format-pr.js';
import type { SheetFormatPr } from './sheet-format-pr.js';

export type { Col } from './cols.js';
export type { SheetDimension } from './dimension.js';
export type { MergeCell } from './merge-cells.js';
export type { Cell, CellFormula, CellType, FormulaType, Row } from './sheet-data.js';
export type { SheetFormatPr } from './sheet-format-pr.js';

/**
 * `xl/worksheets/sheet*.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.3.1.99 `<worksheet>`）。
 * @public
 */
export interface WorksheetPart extends XmlPartModel {
    readonly dimension: SheetDimension | undefined;
    readonly sheetFormatPr: SheetFormatPr | undefined;
    readonly cols: readonly Col[];
    readonly rows: ReadonlyMap<number, Row>;
    readonly mergeCells: readonly MergeCell[];
}

/**
 * 通过 `XmlReader` 单遍流式解析工作表 Part 为忠实的 `WorksheetPart`。
 */
export function parseWorksheetPart(part: Part): WorksheetPart {
    const bytes = part.bytes();
    const partPath = part.path;

    let dimension: SheetDimension | undefined;
    let sheetFormatPr: SheetFormatPr | undefined;
    const cols: Col[] = [];
    let rows: ReadonlyMap<number, Row> | undefined;
    let mergeCells: readonly MergeCell[] | undefined;

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'worksheet')) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Expected root element <worksheet> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            switch (child.name) {
                case 'dimension':
                    if (dimension !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <dimension> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    dimension = readDimension(child, partPath);
                    break;
                case 'sheetFormatPr':
                    if (sheetFormatPr !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sheetFormatPr> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sheetFormatPr = readSheetFormatPr(child, partPath);
                    break;
                case 'cols':
                    cols.push(...readCols(r, partPath));
                    break;
                case 'sheetData':
                    if (rows !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sheetData> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    rows = readSheetData(r, partPath);
                    break;
                case 'mergeCells':
                    if (mergeCells !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <mergeCells> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    mergeCells = readMergeCells(r, partPath);
                    break;
            }
        });
    });

    return {
        path: partPath,
        rawPart: part,
        rawXml: createLazyRawXml(bytes),
        dimension,
        sheetFormatPr,
        cols,
        rows: rows ?? new Map<number, Row>(),
        mergeCells: mergeCells ?? [],
    };
}
