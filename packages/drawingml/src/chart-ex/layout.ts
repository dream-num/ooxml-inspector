import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseChartDoubleValue } from '../chart/values.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { parseUnsignedInt } from '../common/values.js';
import type { ChartExReader } from './reader.js';

/** 分箱数量或宽度的声明来源与数值。 @public */
export interface ChartExBinValue {
    readonly source: 'val' | 'text';
    readonly value: number;
}

/** ChartEx 直方图分箱。source 区分 Excel 的 val 属性与 XSD 的元素文本。 @public */
export interface ChartExBinning {
    readonly intervalClosed: 'l' | 'r' | undefined;
    readonly underflow: number | 'auto' | undefined;
    readonly overflow: number | 'auto' | undefined;
    readonly binCount: ChartExBinValue | undefined;
    readonly binSize: ChartExBinValue | undefined;
}

/** 系列布局中显式声明的显示选项、统计方法、分箱与小计。 @public */
export interface ChartExLayoutProperties {
    readonly parentLabelLayout: 'none' | 'banner' | 'overlapping' | undefined;
    readonly regionLabelLayout: 'none' | 'bestFitOnly' | 'showAll' | undefined;
    readonly visibility:
        | {
              readonly connectorLines: boolean | undefined;
              readonly meanLine: boolean | undefined;
              readonly meanMarker: boolean | undefined;
              readonly nonoutliers: boolean | undefined;
              readonly outliers: boolean | undefined;
          }
        | undefined;
    readonly aggregation: true | undefined;
    readonly binning: ChartExBinning | undefined;
    readonly statistics:
        | { readonly quartileMethod: 'inclusive' | 'exclusive' | undefined }
        | undefined;
    readonly subtotals: readonly number[] | undefined;
    readonly extLst: readonly DrawingExtension[];
}

function readBinning(r: ChartExReader, tag: XmlStartTag): ChartExBinning {
    function bound(name: string) {
        const value = tag.attr(name);
        return value === undefined || value === 'auto'
            ? value
            : parseChartDoubleValue(value, name, r.path);
    }
    const intervalClosed = r.optionalEnum(tag, 'intervalClosed', ['l', 'r']);
    const underflow = bound('underflow');
    const overflow = bound('overflow');
    let binSize: ChartExBinValue | undefined;
    let binCount: ChartExBinValue | undefined;
    r.children([['binSize', 'binCount']], (child) => {
        const name = child.name;
        const { source, raw } = r.valueSource(child);
        if (name === 'binSize')
            binSize = { source, value: parseChartDoubleValue(raw, name, r.path) };
        else binCount = { source, value: parseUnsignedInt(raw, name, 'INVALID_CHART', r.path) };
    });
    return { intervalClosed, underflow, overflow, binSize, binCount };
}

export function readLayoutProperties(r: ChartExReader): ChartExLayoutProperties {
    let parentLabelLayout: ChartExLayoutProperties['parentLabelLayout'];
    let regionLabelLayout: ChartExLayoutProperties['regionLabelLayout'];
    let visibility: ChartExLayoutProperties['visibility'];
    let aggregation: true | undefined;
    let binning: ChartExBinning | undefined;
    let statistics: ChartExLayoutProperties['statistics'];
    let subtotals: number[] | undefined;
    const extLst = r.children(
        [
            'parentLabelLayout',
            'regionLabelLayout',
            'visibility',
            ['aggregation', 'binning'],
            'geography',
            'statistics',
            'subtotals',
            'extLst',
        ],
        (tag) => {
            switch (tag.name) {
                case 'parentLabelLayout':
                    parentLabelLayout = r.enum(
                        r.required(tag, 'val'),
                        ['none', 'banner', 'overlapping'],
                        tag.name,
                    );
                    break;
                case 'regionLabelLayout':
                    regionLabelLayout = r.enum(
                        r.required(tag, 'val'),
                        ['none', 'bestFitOnly', 'showAll'],
                        tag.name,
                    );
                    break;
                case 'visibility':
                    visibility = {
                        connectorLines: r.bool(tag, 'connectorLines'),
                        meanLine: r.bool(tag, 'meanLine'),
                        meanMarker: r.bool(tag, 'meanMarker'),
                        nonoutliers: r.bool(tag, 'nonoutliers'),
                        outliers: r.bool(tag, 'outliers'),
                    };
                    break;
                case 'aggregation':
                    aggregation = true;
                    break;
                case 'binning':
                    binning = readBinning(r, tag);
                    break;
                case 'statistics':
                    statistics = {
                        quartileMethod: r.optionalEnum(tag, 'quartileMethod', [
                            'inclusive',
                            'exclusive',
                        ]),
                    };
                    break;
                case 'subtotals': {
                    const ids: number[] = [];
                    r.children(['idx'], (child) => ids.push(r.uint(child, 'val')), ['idx']);
                    subtotals = ids;
                    break;
                }
            }
        },
    );
    return {
        parentLabelLayout,
        regionLabelLayout,
        visibility,
        aggregation,
        binning,
        statistics,
        subtotals,
        extLst,
    };
}
