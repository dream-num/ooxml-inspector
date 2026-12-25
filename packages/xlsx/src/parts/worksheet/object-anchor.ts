import { DrawingMlError } from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { SPREADSHEET_STRICT_NS, isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type DrawingMarker, XDR_NS, XDR_STRICT_NS, readMarker } from '../shared/drawing-marker.js';

/**
 * 工作表中的对象锚点。端点保留实际命名空间，以区分 Schema 与 Excel 写法。
 * @public
 */
export interface WorksheetObjectAnchor {
    readonly moveWithCells: boolean | undefined;
    readonly sizeWithCells: boolean | undefined;
    readonly zOrder: number | undefined;
    readonly from: DrawingMarker & { readonly namespace: string };
    readonly to: DrawingMarker & { readonly namespace: string };
}

function invalid(path: string, reason: string, cause?: unknown) {
    return new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path, cause });
}

export function readObjectAttr<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (value: string) => T | undefined,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const text = trimXmlWs(raw);
    const value = text === text.trim() ? parse(text) : undefined;
    if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`);
    return value;
}

export function readAnchor(r: XmlReader, tag: XmlStartTag, path: string): WorksheetObjectAnchor {
    const xdr = tag.namespace === SPREADSHEET_STRICT_NS ? XDR_STRICT_NS : XDR_NS;
    const moveWithCells = readObjectAttr(tag, path, 'moveWithCells', parseXmlBoolean);
    const sizeWithCells = readObjectAttr(tag, path, 'sizeWithCells', parseXmlBoolean);
    const zOrder = readObjectAttr(tag, path, 'z-order', parseUnsignedInt);
    let from: WorksheetObjectAnchor['from'] | undefined;
    let to: WorksheetObjectAnchor['to'] | undefined;
    r.readChildren((child) => {
        const ns = child.namespace;
        if (ns !== xdr && ns !== tag.namespace) {
            if (isSpreadsheetNs(ns) || ns === XDR_NS || ns === XDR_STRICT_NS)
                throw invalid(path, 'Inconsistent anchor namespace');
            return;
        }
        if (!ns || to || child.name !== (from ? 'to' : 'from'))
            throw invalid(path, `Unexpected <${child.name}> in <anchor>`);
        try {
            const point = {
                namespace: ns,
                ...readMarker(r, xdr, from ? 'to' : 'from', path, 'INVALID_WORKSHEET'),
            };
            if (!from) from = point;
            else to = point;
        } catch (e) {
            if (e instanceof DrawingMlError) throw invalid(path, e.message, e);
            throw e;
        }
    });
    if (!from || !to) throw invalid(path, 'Missing <from> or <to> in <anchor>');
    return { moveWithCells, sizeWithCells, zOrder, from, to };
}
