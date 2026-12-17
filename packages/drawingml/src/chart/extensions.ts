import type { XmlReader } from '@ooxml-inspector/xml';

import type { UnknownDrawingExtension } from '../common/ext-lst.js';
import { parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';

const DATA_DISPLAY_URI = '{56B9EC1D-385E-4148-901F-78D8002777C0}';
const C16R3_NS = 'http://schemas.microsoft.com/office/drawing/2017/03/chart';

/**
 * 图表数据的显示选项（[MS-ODRAWXML] §2.33.3.2）。
 * @public
 */
export interface ChartDataDisplayOptions16Extension {
    readonly type: 'dataDisplayOptions16';
    readonly uri: string;
    /** 是否将 #N/A 按空白单元格显示。元素缺失时为 undefined，省略 val 时为 false。 */
    readonly dispNaAsBlank: boolean | undefined;
}

/**
 * 图表主体 c:chart 下的扩展条目。
 * @public
 */
export type ChartExtension = ChartDataDisplayOptions16Extension | UnknownDrawingExtension;

function invalid(reason: string, path: string): never {
    throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
}

function readDataDisplayOptions(
    r: XmlReader,
    uri: string,
    path: string,
): ChartDataDisplayOptions16Extension {
    let found = false;
    let dispNaAsBlank: boolean | undefined;
    r.readChildren((options) => {
        if (found || options.namespace !== C16R3_NS || options.name !== 'dataDisplayOptions16') {
            invalid('Expected a single <c16r3:dataDisplayOptions16> in <c:ext>', path);
        }
        found = true;
        r.readChildren((child) => {
            if (
                dispNaAsBlank !== undefined ||
                child.namespace !== C16R3_NS ||
                child.name !== 'dispNaAsBlank'
            ) {
                invalid(
                    `Unexpected or duplicate <${child.name}> in <c16r3:dataDisplayOptions16>`,
                    path,
                );
            }
            // CT_BooleanFalse 与标准图表的 CT_Boolean 默认值相反。
            const val = child.attr('val');
            dispNaAsBlank =
                val === undefined
                    ? false
                    : parseXmlBoolean(val, '<c16r3:dispNaAsBlank>', 'INVALID_CHART', path);
            r.readChildren(() => invalid('Unexpected child of <c16r3:dispNaAsBlank>', path));
        });
    });
    if (!found) invalid('Missing <c16r3:dataDisplayOptions16> in <c:ext>', path);
    return { type: 'dataDisplayOptions16', uri, dispNaAsBlank };
}

export function readChartExtLst(
    r: XmlReader,
    cNs: string,
    path: string,
): readonly ChartExtension[] {
    const list: ChartExtension[] = [];
    r.readChildren((child) => {
        if (child.namespace !== cNs) return;
        if (child.name !== 'ext') invalid(`Unexpected <c:${child.name}> in <c:extLst>`, path);
        const raw = child.attr('uri');
        const uri = raw === undefined ? undefined : trimXmlWs(raw);
        if (uri !== undefined && uri.toUpperCase() === DATA_DISPLAY_URI) {
            list.push(readDataDisplayOptions(r, uri, path));
        } else {
            list.push({ type: 'unknown', uri, node: r.readNode() });
        }
    });
    return list;
}
