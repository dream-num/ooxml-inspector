import type { XmlNode, XmlReader } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { UnknownDrawingExtension } from '../common/ext-lst.js';
import { parseXmlBoolean } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import { readChartLines } from './values.js';
import type { ChartLines } from './values.js';

const DATA_LABELS_URI = '{CE6537A1-D6FC-4F65-9D91-7224C49458BB}';
const C15_NS = 'http://schemas.microsoft.com/office/drawing/2012/chart';

/**
 * 数据标签集合扩展内的一个子元素。开关的 val 省略时保留 undefined。
 * @public
 */
export type ChartDataLabelsExtensionChild =
    | { readonly type: 'showLeaderLines'; readonly val: boolean | undefined }
    | ({ readonly type: 'leaderLines' } & ChartLines)
    | { readonly type: 'unknown'; readonly node: XmlNode };

/**
 * `c:dLbls` 的扩展条目（[MS-ODRAWXML] §2.2.1.2）。同一个扩展可包含多个有序子元素。
 * @public
 */
export type ChartDataLabelsExtension =
    | UnknownDrawingExtension
    | {
          readonly type: 'dataLabels';
          readonly uri: string;
          readonly children: readonly ChartDataLabelsExtensionChild[];
      };

export function readDataLabelsExtLst(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    path: string,
): readonly ChartDataLabelsExtension[] {
    return readDrawingExtLst<ChartDataLabelsExtension>(
        r,
        cNs,
        false,
        'INVALID_CHART',
        path,
        (uri) => {
            if (uri.toUpperCase() !== DATA_LABELS_URI) return undefined;
            const children: ChartDataLabelsExtensionChild[] = [];
            r.readChildren((child) => {
                if (child.namespace === C15_NS && child.name === 'showLeaderLines') {
                    const raw = child.attr('val');
                    const val =
                        raw === undefined
                            ? undefined
                            : parseXmlBoolean(raw, '<c15:showLeaderLines>', 'INVALID_CHART', path);
                    r.readChildren(() => {
                        throw new DrawingMlError(
                            'INVALID_CHART',
                            `Unexpected child of <c15:showLeaderLines> in ${path}`,
                            { path },
                        );
                    });
                    children.push({ type: 'showLeaderLines', val });
                } else if (child.namespace === C15_NS && child.name === 'leaderLines') {
                    children.push({ type: 'leaderLines', ...readChartLines(r, cNs, dmlNs, path) });
                } else {
                    children.push({ type: 'unknown', node: r.readNode() });
                }
            });
            return { type: 'dataLabels', uri, children };
        },
    );
}
