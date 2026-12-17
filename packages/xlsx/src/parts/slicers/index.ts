import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

const XR10 = 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision10';
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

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
        const slicers: Slicer[] = [];
        const uids = new Set<string>();
        r.readChildren((tag) => {
            if (tag.namespace !== X14 || tag.name !== 'slicer')
                throw invalid(path, 'Expected x14:slicer');
            const slicer = readSlicer(r, tag, path);
            if (slicer.uid !== undefined) {
                if (uids.has(slicer.uid)) throw invalid(path, 'Duplicate xr10:uid in x14:slicers');
                uids.add(slicer.uid);
            }
            slicers.push(slicer);
        });
        if (!slicers.length) throw invalid(path, 'Missing x14:slicer');
        if (uids.size && uids.size !== slicers.length)
            throw invalid(path, 'Missing xr10:uid in x14:slicers');
        return { path, rawPart: part, xmlDocument: createLazyXmlDocument(bytes), slicers };
    });
}

function readSlicer(r: XmlReader, tag: XmlStartTag, path: string): Slicer {
    function attr<T>(key: string, parse: (value: string) => T | undefined): T | undefined {
        const raw = tag.attr(key);
        if (raw === undefined) return;
        const value = parse(raw);
        if (value === undefined) throw invalid(path, `Invalid ${key} on x14:slicer`);
        return value;
    }
    const name = attr('name', decodeXstring);
    const caption = attr('caption', decodeXstring);
    const cache = attr('cache', decodeXstring);
    const rowHeight = attr('rowHeight', parseUnsignedInt);
    const columnCount = attr('columnCount', parseUnsignedInt);
    const rawUid = tag.attr('uid', XR10);
    const uid = rawUid === undefined ? undefined : trimXmlWs(rawUid);
    if (!name || Array.from(name).length > 32767 || caption === '')
        throw invalid(path, 'Invalid slicer name or caption');
    if (!cache || rowHeight === undefined)
        throw invalid(path, 'Missing cache or rowHeight on x14:slicer');
    if (uid !== undefined && !GUID.test(uid)) throw invalid(path, 'Invalid xr10:uid');
    if (columnCount !== undefined && (columnCount < 1 || columnCount > 20000))
        throw invalid(path, 'Invalid slicer columnCount');
    const attrs = {
        name,
        caption,
        columnCount,
        cache,
        uid,
        rowHeight,
        startItem: attr('startItem', parseUnsignedInt),
        showCaption: attr('showCaption', parseXmlBoolean),
        level: attr('level', parseUnsignedInt),
        style: attr('style', decodeXstring),
        lockedPosition: attr('lockedPosition', parseXmlBoolean),
    };
    let extLst: Slicer['extLst'] | undefined;
    r.readChildren((child) => {
        if (extLst || child.namespace !== X14 || child.name !== 'extLst')
            throw invalid(path, 'Expected a single x14:extLst');
        extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_SLICERS', path);
    });
    return { ...attrs, extLst: extLst ?? [] };
}
