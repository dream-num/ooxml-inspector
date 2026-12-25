import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseUnsignedInt, parseXmlBoolean, parseXmlToken } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type DrawingMarker, readAnchorMarkers } from '../shared/drawing-marker.js';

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

export function readObjectAttr<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (value: string) => T | undefined,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const value = parseXmlToken(raw, parse);
    if (value === undefined) {
        throw new XlsxError('INVALID_WORKSHEET', `Invalid ${name} on <${tag.name}> in ${path}`, {
            path,
        });
    }
    return value;
}

export function readAnchor(r: XmlReader, tag: XmlStartTag, path: string): WorksheetObjectAnchor {
    const moveWithCells = readObjectAttr(tag, path, 'moveWithCells', parseXmlBoolean);
    const sizeWithCells = readObjectAttr(tag, path, 'sizeWithCells', parseXmlBoolean);
    const zOrder = readObjectAttr(tag, path, 'z-order', parseUnsignedInt);
    const { from, to } = readAnchorMarkers(r, tag, path, 'INVALID_WORKSHEET');
    return { moveWithCells, sizeWithCells, zOrder, from, to };
}
