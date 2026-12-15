import type { XmlNode } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import type { CellRange } from '../../common/cell-ref.js';
import { isSpreadsheetNode } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表中的单个合并单元格区域（对应 `<mergeCell>`，ECMA-376 Part 1 §18.3.1.54）。
 * @public
 */
export interface MergeCell extends CellRange {
    /** 对应的底层 `<mergeCell>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

/**
 * 解析 `<mergeCells>` 元素节点及其全部 `<mergeCell>` 子元素。
 */
export function parseMergeCells(mergeCellsNode: XmlNode, partPath: string): readonly MergeCell[] {
    const merges: MergeCell[] = [];

    mergeCellsNode.forEachChild((mergeNode) => {
        if (!isSpreadsheetNode(mergeNode, 'mergeCell')) {
            return;
        }
        const rawRef = mergeNode.attr('ref');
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

        merges.push({
            ...range,
            rawXml: mergeNode,
        });
    });

    return merges;
}
