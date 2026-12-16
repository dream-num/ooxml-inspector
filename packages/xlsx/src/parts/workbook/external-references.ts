import type { XmlReader } from '@ooxml-inspector/xml';

import { getRelTagAttr, isSpreadsheetTag } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作簿外部链接关系引用（对应 `<externalReference>`，ECMA-376 Part 1 §18.2.8）。
 * @public
 */
export interface ExternalReferenceRef {
    readonly rId: string;
}

/**
 * 流式读取 `<externalReferences>` 容器节点。
 */
export function readExternalReferences(
    r: XmlReader,
    partPath: string,
): readonly ExternalReferenceRef[] {
    const out: ExternalReferenceRef[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'externalReference')) {
            return;
        }
        const rId = getRelTagAttr(child, 'id');
        if (rId === undefined || rId.length === 0) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Missing required r:id on <externalReference> in ${partPath}`,
                { path: partPath },
            );
        }
        out.push({ rId });
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `<externalReferences> requires at least one <externalReference> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}
