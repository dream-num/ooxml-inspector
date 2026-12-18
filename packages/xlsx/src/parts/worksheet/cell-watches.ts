import type { XmlReader } from '@ooxml-inspector/xml';

import { parseCellRef } from '../../common/cell-ref.js';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表监视窗口中的单格引用（ECMA-376 Part 1 §18.3.1.8）。
 * @public
 */
export interface CellWatch {
    /** 单格地址原文，可以指向未写入 sheetData 的空白格。 */
    readonly r: string;
}

export function readCellWatches(reader: XmlReader, path: string): readonly CellWatch[] {
    const items: CellWatch[] = [];
    reader.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name !== 'cellWatch') {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Unexpected <${child.name}> in <cellWatches> in ${path}`,
                { path },
            );
        }
        const r = child.attr('r');
        if (r === undefined || r.length === 0) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Missing or empty r on <cellWatch> in ${path}`,
                { path },
            );
        }
        if (parseCellRef(r) === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid r ${JSON.stringify(r)} on <cellWatch> in ${path}`,
                { path, cellRef: r },
            );
        }
        reader.readChildren((nested) => {
            if (isSpreadsheetNs(nested.namespace)) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Unexpected <${nested.name}> in <cellWatch> in ${path}`,
                    { path },
                );
            }
        });
        items.push({ r });
    });
    if (items.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<cellWatches> requires at least one <cellWatch> in ${path}`,
            { path },
        );
    }
    return items;
}
