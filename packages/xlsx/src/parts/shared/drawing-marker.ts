import { type DrawingCoordinate, parseDrawingCoordinate } from '@ooxml-inspector/drawingml';
import type { XmlReader } from '@ooxml-inspector/xml';

import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

export const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
export const XDR_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';

/**
 * 单元格锚点坐标（`<xdr:from>` / `<xdr:to>`，ECMA-376 Part 1 §20.5.2.15 `CT_Marker`）。
 * `col` 与 `row` 为 0-based 整数索引；`colOff` 与 `rowOff` 为 EMU 偏移量（或度量串）。
 * @public
 */
export interface DrawingMarker {
    readonly col: number;
    readonly colOff: DrawingCoordinate;
    readonly row: number;
    readonly rowOff: DrawingCoordinate;
}

const XML_INT_PATTERN = /^[+-]?\d+$/;
const MAX_SIGNED_INT = 2147483647;
export function readMarker(
    r: XmlReader,
    xdrNs: string,
    name: 'from' | 'to',
    partPath: string,
    code: 'INVALID_DRAWING' | 'INVALID_WORKSHEET' = 'INVALID_DRAWING',
): DrawingMarker {
    let col: number | undefined;
    let colOff: DrawingCoordinate | undefined;
    let row: number | undefined;
    let rowOff: DrawingCoordinate | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== xdrNs) {
            return;
        }
        if (child.name === 'col' && stage === 0) {
            stage = 1;
            col = parseNonNegInt(r.readText(), `<xdr:${name}>/<xdr:col>`, partPath, code);
            return;
        }
        if (child.name === 'colOff' && stage === 1) {
            stage = 2;
            colOff = parseDrawingCoordinate(
                r.readText(),
                `<xdr:${name}>/<xdr:colOff>`,
                'INVALID_DRAWING',
                partPath,
            );
            return;
        }
        if (child.name === 'row' && stage === 2) {
            stage = 3;
            row = parseNonNegInt(r.readText(), `<xdr:${name}>/<xdr:row>`, partPath, code);
            return;
        }
        if (child.name === 'rowOff' && stage === 3) {
            stage = 4;
            rowOff = parseDrawingCoordinate(
                r.readText(),
                `<xdr:${name}>/<xdr:rowOff>`,
                'INVALID_DRAWING',
                partPath,
            );
            return;
        }
        throw new XlsxError(
            code,
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:${name}> in ${partPath}`,
            { path: partPath },
        );
    });

    if (col === undefined || colOff === undefined || row === undefined || rowOff === undefined) {
        throw new XlsxError(
            code,
            `<xdr:${name}> requires col, colOff, row, and rowOff in ${partPath}`,
            { path: partPath },
        );
    }
    return { col, colOff, row, rowOff };
}

function parseNonNegInt(
    raw: string,
    context: string,
    partPath: string,
    code: 'INVALID_DRAWING' | 'INVALID_WORKSHEET',
): number {
    const trimmed = trimXmlWs(raw);
    if (!XML_INT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            code,
            `Invalid integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > MAX_SIGNED_INT) {
        throw new XlsxError(
            code,
            `Integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}
