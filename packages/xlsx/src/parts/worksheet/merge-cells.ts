import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import type { CellRange } from '../../common/cell-ref.js';
import { isSpreadsheetTag } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表中的单个合并单元格区域（对应 `<mergeCell>`，ECMA-376 Part 1 §18.3.1.54）。
 * @public
 */
export type MergeCell = CellRange;

/**
 * 流式读取 `<mergeCells>` 容器节点下的全部 `<mergeCell>` 子元素。
 */
export function readMergeCells(r: XmlReader, partPath: string): readonly MergeCell[] {
    const merges: MergeCell[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'mergeCell')) {
            return;
        }
        merges.push(readMergeCell(child, partPath));
    });
    return merges;
}

function readMergeCell(tag: XmlStartTag, partPath: string): MergeCell {
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Missing ref attribute on <mergeCell> in ${partPath}`,
            { path: partPath },
        );
    }

    const range = parseCellRange(rawRef);
    if (range === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid <mergeCell> ref ${JSON.stringify(rawRef)} in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }

    return range;
}
