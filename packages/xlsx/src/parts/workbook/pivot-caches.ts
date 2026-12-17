import type { XmlReader } from '@ooxml-inspector/xml';

import { getRelTagAttr, isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作簿中的透视缓存引用（ECMA-376 Part 1 §18.2.17）。
 * @public
 */
export interface PivotCacheRef {
    /** 当前工作簿内的缓存标识，可为零。 */
    readonly cacheId: number;
    /** 指向缓存定义 Part 的工作簿关系 ID。 */
    readonly rId: string;
}

export function readPivotCaches(r: XmlReader, path: string): readonly PivotCacheRef[] {
    const refs: PivotCacheRef[] = [];
    const ids = new Set<number>();
    function invalid(reason: string) {
        return new XlsxError('INVALID_WORKBOOK', `${reason} in ${path}`, { path });
    }

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'pivotCache') {
            throw invalid(`Unexpected <${child.name}> in <pivotCaches>`);
        }
        const rawId = child.attr('cacheId');
        const cacheId = rawId === undefined ? undefined : parseUnsignedInt(rawId);
        if (cacheId === undefined) throw invalid('Missing or invalid cacheId on <pivotCache>');
        if (ids.has(cacheId)) throw invalid(`Duplicate pivotCache cacheId ${cacheId}`);

        const rId = getRelTagAttr(child, 'id');
        if (!rId?.trim()) throw invalid('Missing or empty r:id on <pivotCache>');
        r.readChildren((nested) => {
            if (isSpreadsheetNs(nested.namespace))
                throw invalid(`Unexpected <${nested.name}> in <pivotCache>`);
        });

        ids.add(cacheId);
        refs.push({ cacheId, rId });
    });
    if (!refs.length) throw invalid('<pivotCaches> requires at least one <pivotCache>');
    return refs;
}
