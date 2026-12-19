import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { X14 } from '../../common/namespace.js';
import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

import { SlicerReader } from '../shared/slicer-reader.js';

/** 工作表引用的切片器视图集合（[MS-XLSX] §2.1.5）。
 * @public
 */
export interface SlicersPart extends XmlPartModel {
    readonly slicers: readonly Slicer[];
}

/** 切片器视图。cache 是缓存名称，rowHeight 使用 EMU。
 * @public
 */
export interface Slicer {
    readonly name: string;
    readonly uid: string | undefined;
    readonly cache: string;
    readonly caption: string | undefined;
    readonly startItem: number | undefined;
    readonly columnCount: number | undefined;
    readonly showCaption: boolean | undefined;
    readonly level: number | undefined;
    readonly style: string | undefined;
    readonly lockedPosition: boolean | undefined;
    readonly rowHeight: number;
    readonly extLst: readonly UnknownExtension[];
}

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_SLICERS', `${reason} in ${path}`, { path });
}

export function parseSlicersPart(part: Part): SlicersPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.namespace !== X14 || root.name !== 'slicers')
            throw invalid(path, 'Expected x14:slicers');
        const reader = new SlicerReader(r, path, 'INVALID_SLICERS');
        const slicers: Slicer[] = [];
        const uids = new Set<string>();
        r.readChildren((tag) => {
            if (tag.namespace !== X14 || tag.name !== 'slicer')
                throw invalid(path, 'Expected x14:slicer');
            const slicer = readSlicer(reader, tag);
            if (slicer.uid !== undefined) {
                if (uids.has(slicer.uid)) throw invalid(path, 'Duplicate xr10:uid in x14:slicers');
                uids.add(slicer.uid);
            }
            slicers.push(slicer);
        });
        if (!slicers.length) throw invalid(path, 'Missing x14:slicer');
        if (uids.size && uids.size !== slicers.length)
            throw invalid(path, 'Missing xr10:uid in x14:slicers');
        return {
            path,
            rawPart: part,
            diagnostics: EMPTY_DIAGNOSTICS,
            xmlDocument: createLazyXmlDocument(bytes),
            slicers,
        };
    });
}

function readSlicer(reader: SlicerReader, tag: XmlStartTag): Slicer {
    const { r, path } = reader;
    const name = reader.text(tag, 'name');
    const caption = reader.text(tag, 'caption');
    const cache = reader.text(tag, 'cache');
    const rowHeight = reader.uint(tag, 'rowHeight');
    const columnCount = reader.uint(tag, 'columnCount');
    const uid = reader.uid(tag);
    if (!name || Array.from(name).length > 32767 || caption === '')
        throw invalid(path, 'Invalid slicer name or caption');
    if (!cache || rowHeight === undefined)
        throw invalid(path, 'Missing cache or rowHeight on x14:slicer');
    if (columnCount !== undefined && (columnCount < 1 || columnCount > 20000))
        throw invalid(path, 'Invalid slicer columnCount');
    const attrs = {
        name,
        caption,
        columnCount,
        cache,
        uid,
        rowHeight,
        startItem: reader.uint(tag, 'startItem'),
        showCaption: reader.bool(tag, 'showCaption'),
        level: reader.uint(tag, 'level'),
        style: reader.text(tag, 'style'),
        lockedPosition: reader.bool(tag, 'lockedPosition'),
    };
    let extLst: Slicer['extLst'] | undefined;
    r.readChildren((child) => {
        if (extLst || child.namespace !== X14 || child.name !== 'extLst')
            throw invalid(path, 'Expected a single x14:extLst');
        extLst = reader.readExtensions();
    });
    return { ...attrs, extLst: extLst ?? [] };
}
