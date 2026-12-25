import type { XmlReader } from '@ooxml-inspector/xml';
import { X14, X15, getRelTagAttr, isSpreadsheetNs } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { readExtensionChild } from '../shared/ext-lst.js';
import { type PivotCacheRef, readPivotCaches } from '../workbook/pivot-caches.js';

/** 工作簿中的时间线缓存关系（[MS-XLSX] §2.4.49）。 @public */
export interface TimelineCacheRefsExtension {
    readonly type: 'timelineCacheRefs';
    readonly uri: string;
    readonly timelineCacheRefs: readonly { readonly rId: string }[];
}
/** 时间线关联的透视缓存引用，与工作簿根部的 pivotCaches 分开（§2.4.51）。 @public */
export interface TimelineCachePivotCachesExtension {
    readonly type: 'timelineCachePivotCaches';
    readonly uri: string;
    readonly pivotCaches: readonly PivotCacheRef[];
}
/** 工作表中的时间线视图部件关系（§2.4.50）。 @public */
export interface TimelineRefsExtension {
    readonly type: 'timelineRefs';
    readonly uri: string;
    readonly timelineRefs: readonly { readonly rId: string }[];
}
/** 透视缓存是否声明时间线数据（§2.4.56）。 @public */
export interface TimelinePivotCacheDefinitionExtension {
    readonly type: 'timelinePivotCacheDefinition';
    readonly uri: string;
    readonly timelineData: boolean | undefined;
}

function references(r: XmlReader, path: string, name: 'timelineCacheRef' | 'timelineRef') {
    const code = name === 'timelineCacheRef' ? 'INVALID_WORKBOOK' : 'INVALID_WORKSHEET';
    const refs: { rId: string }[] = [];
    function invalid(reason: string) {
        return new XlsxError(code, `${reason} in ${path}`, { path });
    }
    r.readChildren((child) => {
        if (child.namespace !== X15 && child.namespace !== X14 && !isSpreadsheetNs(child.namespace))
            return;
        const rId = getRelTagAttr(child, 'id');
        if (child.namespace !== X15 || child.name !== name || rId === undefined)
            throw invalid(`Expected x15:${name} with r:id`);
        r.readChildren((nested) => {
            if (
                nested.namespace === X15 ||
                nested.namespace === X14 ||
                isSpreadsheetNs(nested.namespace)
            )
                throw invalid(`Unexpected <${nested.name}> in x15:${name}`);
        });
        refs.push({ rId });
    });
    if (!refs.length) throw invalid(`Missing x15:${name}`);
    return refs;
}

export function readTimelineCacheRefs(
    r: XmlReader,
    path: string,
    uri: string | undefined,
): TimelineCacheRefsExtension | TimelineCachePivotCachesExtension | undefined {
    if (!uri) return;
    switch (uri.toUpperCase()) {
        case '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}':
            return {
                type: 'timelineCacheRefs',
                uri,
                timelineCacheRefs: readExtensionChild(
                    r,
                    X15,
                    'timelineCacheRefs',
                    path,
                    () => references(r, path, 'timelineCacheRef'),
                    'INVALID_WORKBOOK',
                ),
            };
        case '{A2CB5862-8E78-49C6-8D9D-AF26E26ADB89}':
            return {
                type: 'timelineCachePivotCaches',
                uri,
                pivotCaches: readExtensionChild(
                    r,
                    X15,
                    'timelineCachePivotCaches',
                    path,
                    () => readPivotCaches(r, path),
                    'INVALID_WORKBOOK',
                ),
            };
    }
}

export function readTimelineRefs(
    r: XmlReader,
    path: string,
    uri: string,
): TimelineRefsExtension | undefined {
    if (uri.toUpperCase() !== '{7E03D99C-DC04-49D9-9315-930204A7B6E9}') return;
    return {
        type: 'timelineRefs',
        uri,
        timelineRefs: readExtensionChild(
            r,
            X15,
            'timelineRefs',
            path,
            () => references(r, path, 'timelineRef'),
            'INVALID_WORKSHEET',
        ),
    };
}
