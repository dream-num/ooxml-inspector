import type { XmlReader } from '@ooxml-inspector/xml';
import { type ChartSeriesFilterExtension, FILTER_URI, readSeriesFilter } from './filtered-data.js';
import { type ChartUniqueIdExtension, readUniqueId } from './point-extensions.js';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { UnknownDrawingExtension } from '../common/ext-lst.js';
import { DRAWINGML_MAIN_NS } from '../common/namespace.js';
import { DrawingMlError } from '../errors.js';
import { type DrawingShapeProperties, readDrawingShapeProperties } from '../main/shape-props.js';

const INVERT_URI = '{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}';
const C14_NS = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
/**
 * 柱形、条形和气泡系列负值的独立实色填充（MS-ODRAWXML §2.7.3.3）。
 * @public
 */
export interface ChartInvertSolidFillExtension {
    readonly type: 'invertSolidFillFmt';
    readonly uri: string;
    readonly spPr: DrawingShapeProperties;
}

/** 系列的扩展条目。 @public */
export type ChartSeriesExtension =
    | ChartUniqueIdExtension
    | ChartSeriesFilterExtension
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

export function readSeriesExtLst(
    r: XmlReader,
    cNs: string,
    path: string,
    series?: 'bar' | 'bubble',
): readonly ChartSeriesExtension[] {
    return readDrawingExtLst<Exclude<ChartSeriesExtension, UnknownDrawingExtension>>(
        r,
        cNs,
        false,
        'INVALID_CHART',
        path,
        (uri) => {
            if (uri.toUpperCase() === FILTER_URI) return readSeriesFilter(r, uri, path);
            if (series && uri.toUpperCase() === INVERT_URI) return readInvertFill(r, uri, path);
            return readUniqueId(r, uri, path);
        },
    );
}
