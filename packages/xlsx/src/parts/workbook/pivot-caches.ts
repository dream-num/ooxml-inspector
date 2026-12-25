import type { XmlReader } from '@ooxml-inspector/xml';

import { X14, X15, getRelTagAttr, isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtensionChild } from '../shared/ext-lst.js';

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

/** 工作簿的 x14 透视缓存引用（[MS-XLSX] §2.4.12）。 @public */
export interface X14PivotCachesExtension {
    readonly type: 'x14PivotCaches';
    readonly uri: string;
    readonly pivotCaches: readonly PivotCacheRef[];
}

/** 工作簿的 x15 透视缓存引用（[MS-XLSX] §2.4.39）。 @public */
export interface X15PivotCachesExtension {
    readonly type: 'x15PivotCaches';
    readonly uri: string;
    readonly pivotCaches: readonly PivotCacheRef[];
}

export function readPivotCachesExtension(
    r: XmlReader,
    path: string,
    uri: string | undefined,
    ids: Set<number>,
): X14PivotCachesExtension | X15PivotCachesExtension | undefined {
    if (!uri) return;
    const read = (ns: string) =>
        readExtensionChild(
            r,
            ns,
            'pivotCaches',
            path,
            () => readPivotCaches(r, path, ids),
            'INVALID_WORKBOOK',
        );
    switch (uri.toUpperCase()) {
        case '{876F7934-8845-4945-9796-88D515C7AA90}':
            return { type: 'x14PivotCaches', uri, pivotCaches: read(X14) };
        case '{841E416B-1EF1-43B6-AB56-02D37102CBD5}':
            return { type: 'x15PivotCaches', uri, pivotCaches: read(X15) };
    }
}

export function readPivotCaches(
    r: XmlReader,
    path: string,
    ids = new Set<number>(),
): readonly PivotCacheRef[] {
    const refs: PivotCacheRef[] = [];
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
