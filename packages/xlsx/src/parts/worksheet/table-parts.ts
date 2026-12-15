import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { getRelTagAttr, isSpreadsheetTag } from '../../common/namespace.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表关联表格 Part 引用（对应 `<tablePart>`，ECMA-376 Part 1 §18.3.1.94）。
 * @public
 */
export interface TablePartRef {
    readonly rId: string;
}

/**
 * 流式读取 `<tableParts>` 容器节点下的全部 `<tablePart>` 子元素。
 */
export function readTableParts(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
): readonly TablePartRef[] {
    const rawCount = tag.attr('count');
    if (rawCount !== undefined && parseUnsignedInt(rawCount) === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid count ${JSON.stringify(rawCount)} on <tableParts> in ${partPath}`,
            { path: partPath },
        );
    }

    const refs: TablePartRef[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'tablePart')) {
            return;
        }
        const rId = getRelTagAttr(child, 'id');
        if (rId === undefined || rId.length === 0) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Missing or empty r:id on <tablePart> in ${partPath}`,
                { path: partPath },
            );
        }
        refs.push({ rId });
    });
    return refs;
}
