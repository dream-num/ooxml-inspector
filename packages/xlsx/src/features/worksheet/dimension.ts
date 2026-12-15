import type { XmlNode } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import type { CellRange } from '../../common/cell-ref.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表声明的使用范围（对应 `<dimension>`，ECMA-376 Part 1 §18.3.1.35）。
 * @public
 */
export interface SheetDimension extends CellRange {
    /** 对应的底层 `<dimension>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

/**
 * 解析 `<dimension>` 元素节点。
 */
export function parseDimension(dimNode: XmlNode, partPath: string): SheetDimension {
    const rawRef = dimNode.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Missing ref attribute on <dimension> in ${partPath}`,
            { path: partPath },
        );
    }

    const range = parseCellRange(rawRef);
    if (range === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid <dimension> ref ${JSON.stringify(rawRef)} in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }

    return {
        ...range,
        rawXml: dimNode,
    };
}
