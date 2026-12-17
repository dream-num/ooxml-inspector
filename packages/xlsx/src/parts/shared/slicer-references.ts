import type { XmlReader } from '@ooxml-inspector/xml';
import { X14, X15, getRelTagAttr } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { readExtensionChild } from './ext-lst.js';

/** 工作簿切片器缓存引用。namespace 是容器的命名空间，子元素均为 x14。
 * @public
 */
export interface SlicerCachesExtension {
    readonly type: 'slicerCaches';
    readonly uri: string;
    readonly namespace: string;
    readonly slicerCaches: readonly { readonly rId: string }[];
}

/** 工作表切片器视图 Part 引用。
 * @public
 */
export interface X14SlicerListExtension {
    readonly type: 'slicerList';
    readonly uri: string;
    readonly slicers: readonly { readonly rId: string }[];
}

function references(r: XmlReader, path: string, name: 'slicer' | 'slicerCache') {
    const refs: { rId: string }[] = [];
    const code = name === 'slicer' ? 'INVALID_WORKSHEET' : 'INVALID_WORKBOOK';
    r.readChildren((child) => {
        const rId = getRelTagAttr(child, 'id');
        if (child.namespace !== X14 || child.name !== name || !rId?.trim())
            throw new XlsxError(code, `Expected x14:${name} with r:id in ${path}`, { path });
        r.readChildren((nested) => {
            throw new XlsxError(code, `Unexpected <${nested.name}> in <x14:${name}> in ${path}`, {
                path,
            });
        });
        refs.push({ rId });
    });
    if (!refs.length) throw new XlsxError(code, `Missing x14:${name} in ${path}`, { path });
    return refs;
}

export function readSlicerCaches(
    r: XmlReader,
    path: string,
    uri: string | undefined,
): SlicerCachesExtension | undefined {
    if (!uri) return;
    const key = uri.toUpperCase();
    const namespace =
        key === '{BBE1A952-AA13-448E-AADC-164F8A28A991}'
            ? X14
            : key === '{46BE6895-7355-4A93-B00E-2C351335B9C9}'
              ? X15
              : undefined;
    if (!namespace) return;
    const slicerCaches = readExtensionChild(
        r,
        namespace,
        'slicerCaches',
        path,
        () => references(r, path, 'slicerCache'),
        'INVALID_WORKBOOK',
    );
    return { type: 'slicerCaches', uri, namespace, slicerCaches };
}

export function readSlicerList(
    r: XmlReader,
    path: string,
    uri: string,
): X14SlicerListExtension | undefined {
    const key = uri.toUpperCase();
    if (
        key !== '{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}' &&
        key !== '{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}'
    )
        return;
    const slicers = readExtensionChild(
        r,
        X14,
        'slicerList',
        path,
        () => references(r, path, 'slicer'),
        'INVALID_WORKSHEET',
    );
    return { type: 'slicerList', uri, slicers };
}
