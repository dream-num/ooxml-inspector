import type { XmlReader } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { UnknownDrawingExtension } from '../common/ext-lst.js';
import { DrawingMlError } from '../errors.js';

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
 * c:ser、c:dPt 与 c:dLbl 的扩展条目。
 * @public
 */
export type ChartSeriesExtension = ChartUniqueIdExtension | UnknownDrawingExtension;

export function readSeriesExtLst(
    r: XmlReader,
    cNs: string,
    path: string,
): readonly ChartSeriesExtension[] {
    function invalid(reason: string): never {
        throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
    }
    return readDrawingExtLst<ChartUniqueIdExtension>(
        r,
        cNs,
        false,
        'INVALID_CHART',
        path,
        (uri) => {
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
        },
    );
}
