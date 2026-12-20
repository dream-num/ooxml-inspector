import type { XmlReader } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { UnknownDrawingExtension } from '../common/ext-lst.js';
import { DRAWINGML_MAIN_NS } from '../common/namespace.js';
import { DrawingMlError } from '../errors.js';
import { type DrawingShapeProperties, readDrawingShapeProperties } from '../main/shape-props.js';

const INVERT_URI = '{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}';
const C14_NS = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
const UNIQUE_ID_URI = '{C3380CC4-5D6E-409C-BE32-E72D297353CC}';
const C16_NS = 'http://schemas.microsoft.com/office/drawing/2014/chart';

/**
 * Excel 在系列、数据点和单个数据标签上写出的 c16:uniqueId 扩展。
 * @public
 */
export interface ChartUniqueIdExtension {
    readonly type: 'uniqueId';
    readonly uri: string;
    readonly val: string;
}

/**
 * 柱形、条形和气泡系列负值的独立实色填充（MS-ODRAWXML §2.7.3.3）。
 * @public
 */
export interface ChartInvertSolidFillExtension {
    readonly type: 'invertSolidFillFmt';
    readonly uri: string;
    readonly spPr: DrawingShapeProperties;
}

/** 数据点与单个标签的扩展条目。 @public */
export type ChartPointExtension = ChartUniqueIdExtension | UnknownDrawingExtension;

/** 系列的扩展条目。 @public */
export type ChartSeriesExtension =
    | ChartUniqueIdExtension
    | ChartInvertSolidFillExtension
    | UnknownDrawingExtension;

function readInvertFill(r: XmlReader, uri: string, path: string): ChartInvertSolidFillExtension {
    function invalid(reason: string): never {
        throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
    }
    let spPr: DrawingShapeProperties | undefined;
    r.readChildren((tag) => {
        if (spPr || tag.namespace !== C14_NS || tag.name !== 'invertSolidFillFmt')
            invalid('Expected a single c14:invertSolidFillFmt in c:ext');
        r.readChildren((child) => {
            if (spPr || child.namespace !== C14_NS || child.name !== 'spPr')
                invalid('Expected a single c14:spPr in c14:invertSolidFillFmt');
            spPr = readDrawingShapeProperties(r, child, DRAWINGML_MAIN_NS, 'INVALID_CHART', path);
            if (spPr.fill?.type !== 'solidFill') invalid('Missing a:solidFill in c14:spPr');
        });
        if (!spPr) invalid('Missing c14:spPr in c14:invertSolidFillFmt');
    });
    if (!spPr) invalid('Missing c14:invertSolidFillFmt in c:ext');
    return { type: 'invertSolidFillFmt', uri, spPr };
}

function readUniqueId(r: XmlReader, uri: string, path: string): ChartUniqueIdExtension | undefined {
    function invalid(reason: string): never {
        throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
    }
    if (uri.toUpperCase() !== UNIQUE_ID_URI) return undefined;
    let val: string | undefined;
    r.readChildren((child) => {
        if (val !== undefined || child.namespace !== C16_NS || child.name !== 'uniqueId') {
            invalid('Expected a single <c16:uniqueId> in <c:ext>');
        }
        val = child.attr('val');
        if (val === undefined) invalid('Missing val on <c16:uniqueId>');
        r.readChildren(() => invalid('Unexpected child of <c16:uniqueId>'));
    });
    if (val === undefined) invalid('Missing <c16:uniqueId> in <c:ext>');
    return { type: 'uniqueId', uri, val };
}

export function readPointExtLst(
    r: XmlReader,
    cNs: string,
    path: string,
): readonly ChartPointExtension[] {
    return readDrawingExtLst<ChartUniqueIdExtension>(r, cNs, false, 'INVALID_CHART', path, (uri) =>
        readUniqueId(r, uri, path),
    );
}

export function readSeriesExtLst(
    r: XmlReader,
    cNs: string,
    path: string,
    series?: 'bar' | 'bubble',
): readonly ChartSeriesExtension[] {
    return readDrawingExtLst<ChartUniqueIdExtension | ChartInvertSolidFillExtension>(
        r,
        cNs,
        false,
        'INVALID_CHART',
        path,
        (uri) => {
            if (series && uri.toUpperCase() === INVERT_URI) return readInvertFill(r, uri, path);
            return readUniqueId(r, uri, path);
        },
    );
}
