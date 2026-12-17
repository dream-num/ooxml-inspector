import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseChartDoubleValue } from '../chart/values.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { createLazyXmlDocument } from '../common/namespace.js';
import type { DrawingMlPartModel } from '../common/namespace.js';
import { parseUnsignedInt } from '../common/values.js';
import { readDataLabels } from './data-labels.js';
import type { ChartExDataLabels } from './data-labels.js';
import { readChartData, readDashboard, readText } from './data.js';
import type { ChartExChartData, ChartExDashboard, ChartExText } from './data.js';
import { readLayoutProperties } from './layout.js';
import type { ChartExLayoutProperties } from './layout.js';
import { ChartExReader, DRAWINGML_CHART_EX_NS } from './reader.js';

const layouts = [
    'boxWhisker',
    'clusteredColumn',
    'funnel',
    'paretoLine',
    'regionMap',
    'sunburst',
    'treemap',
    'waterfall',
] as const;

/** 系列的坐标轴引用，区分 val 属性与元素文本。 @public */
export interface ChartExAxisId {
    readonly source: 'val' | 'text';
    readonly value: number;
}

/** ChartEx 系列，不解引用 dataId 和 axisIds。 @public */
export interface ChartExSeries {
    readonly layoutId: (typeof layouts)[number];
    readonly hidden: boolean | undefined;
    readonly ownerIdx: number | undefined;
    readonly formatIdx: number | undefined;
    readonly uniqueId: string | undefined;
    readonly tx: ChartExText | undefined;
    readonly dataLabels: ChartExDataLabels | undefined;
    readonly dataId: number | undefined;
    readonly layoutPr: ChartExLayoutProperties | undefined;
    readonly extLst: readonly DrawingExtension[];
    readonly axisIds: readonly ChartExAxisId[];
}

/** ChartEx 坐标轴声明与缩放参数。 @public */
export type ChartExAxis = {
    readonly id: number;
    readonly hidden: boolean | undefined;
    readonly extLst: readonly DrawingExtension[];
} & ChartExScaling;

/** ChartEx 分类轴或数值轴的缩放声明。 @public */
export type ChartExScaling =
    | { readonly catScaling: { readonly gapWidth: number | 'auto' | undefined } }
    | {
          readonly valScaling: {
              readonly min: number | 'auto' | undefined;
              readonly max: number | 'auto' | undefined;
              readonly majorUnit: number | 'auto' | undefined;
              readonly minorUnit: number | 'auto' | undefined;
          };
      };

/** ChartEx 标题或图例的位置声明和扩展。 @public */
export interface ChartExPosition {
    readonly extLst: readonly DrawingExtension[];
    readonly offset: { readonly top: number; readonly left: number } | undefined;
    readonly pos: 'l' | 'r' | 't' | 'b' | undefined;
    readonly align: 'min' | 'ctr' | 'max' | undefined;
    readonly overlay: boolean | undefined;
}

/** ChartEx 图表，保留标题、图例位置及绘图区声明。 @public */
export interface ChartExChart {
    readonly extLst: readonly DrawingExtension[];
    readonly title: (ChartExPosition & { readonly tx: ChartExText | undefined }) | undefined;
    readonly legend: ChartExPosition | undefined;
    readonly plotArea: {
        readonly extLst: readonly DrawingExtension[];
        readonly plotAreaRegion: {
            readonly extLst: readonly DrawingExtension[];
            readonly series: readonly ChartExSeries[];
        };
        readonly axes: readonly ChartExAxis[];
    };
}

/** MS-ODRAWXML 扩展图表部件。 @public */
export type ChartExPart = DrawingMlPartModel & {
    readonly extLst: readonly DrawingExtension[];
    readonly version: string | undefined;
    readonly featureList: string | undefined;
    readonly fallbackImg: string | undefined;
    readonly chartData: ChartExChartData;
} & (
        | { readonly chart: ChartExChart; readonly dashboard: undefined }
        | { readonly dashboard: ChartExDashboard; readonly chart: undefined }
    );

function readSeries(r: ChartExReader, tag: XmlStartTag): ChartExSeries {
    const attrs = {
        layoutId: r.enum(r.required(tag, 'layoutId'), layouts, 'layoutId'),
        hidden: r.bool(tag, 'hidden'),
        ownerIdx: r.optionalUint(tag, 'ownerIdx'),
        formatIdx: r.optionalUint(tag, 'formatIdx'),
        uniqueId: tag.attr('uniqueId'),
    };
    let tx: ChartExText | undefined;
    let dataLabels: ChartExDataLabels | undefined;
    let dataId: number | undefined;
    let layoutPr: ChartExLayoutProperties | undefined;
    const axisIds: ChartExAxisId[] = [];
    const extLst = r.children(
        [
            'tx',
            'spPr',
            'valueColors',
            'valueColorPositions',
            'dataPt',
            'dataLabels',
            'dataId',
            'layoutPr',
            'axisId',
            'extLst',
        ],
        (child) => {
            if (child.name === 'tx') tx = readText(r);
            if (child.name === 'dataLabels') dataLabels = readDataLabels(r, child);
            if (child.name === 'dataId') dataId = r.uint(child, 'val');
            if (child.name === 'layoutPr') layoutPr = readLayoutProperties(r);
            if (child.name === 'axisId') {
                const { source, raw } = r.valueSource(child);
                axisIds.push({
                    source,
                    value: parseUnsignedInt(raw, 'cx:axisId', 'INVALID_CHART', r.path),
                });
            }
        },
        ['dataPt', 'axisId'],
    );
    return { ...attrs, tx, dataLabels, dataId, layoutPr, axisIds, extLst };
}

function readAxis(r: ChartExReader, tag: XmlStartTag): ChartExAxis {
    const id = r.uint(tag, 'id');
    const hidden = r.bool(tag, 'hidden');
    let scaling: ChartExScaling | undefined;
    const extLst = r.children(
        [
            ['catScaling', 'valScaling'],
            'title',
            'units',
            'majorGridlines',
            'minorGridlines',
            'majorTickMarks',
            'minorTickMarks',
            'tickLabels',
            'numFmt',
            'spPr',
            'txPr',
            'extLst',
        ],
        (child) => {
            function value(
                key: string,
                limits?: { minInclusive: number } | { minExclusive: number },
            ) {
                const raw = child.attr(key);
                return raw === undefined || raw === 'auto'
                    ? raw
                    : parseChartDoubleValue(raw, key, r.path, limits);
            }
            if (child.name === 'catScaling')
                scaling = {
                    catScaling: { gapWidth: value('gapWidth', { minInclusive: 0 }) },
                };
            if (child.name === 'valScaling')
                scaling = {
                    valScaling: {
                        min: value('min'),
                        max: value('max'),
                        majorUnit: value('majorUnit', { minExclusive: 0 }),
                        minorUnit: value('minorUnit', { minExclusive: 0 }),
                    },
                };
        },
    );
    return { id, hidden, extLst, ...(scaling ?? r.fail('Missing scaling in <cx:axis>')) };
}

function position(
    r: ChartExReader,
    tag: XmlStartTag,
    onText?: (text: ChartExText) => void,
): ChartExPosition {
    let offset: ChartExPosition['offset'];
    const order = ['spPr', 'txPr', 'offset', 'extLst'];
    if (onText) order.unshift('tx');
    const extLst = r.children(order, (child) => {
        if (child.name === 'tx') onText?.(readText(r));
        if (child.name === 'offset')
            offset = {
                top: parseChartDoubleValue(r.required(child, 'top'), 'top', r.path),
                left: parseChartDoubleValue(r.required(child, 'left'), 'left', r.path),
            };
    });
    return {
        pos: r.optionalEnum(tag, 'pos', ['l', 'r', 't', 'b']),
        align: r.optionalEnum(tag, 'align', ['min', 'ctr', 'max']),
        overlay: r.bool(tag, 'overlay'),
        offset,
        extLst,
    };
}

function readChart(r: ChartExReader): ChartExChart {
    let title: ChartExChart['title'];
    let legend: ChartExPosition | undefined;
    let plotArea: ChartExChart['plotArea'] | undefined;
    const extLst = r.children(['title', 'plotArea', 'legend', 'extLst'], (tag) => {
        if (tag.name === 'title') {
            let tx: ChartExText | undefined;
            const attrs = position(r, tag, (text) => {
                tx = text;
            });
            title = { ...attrs, tx };
        } else if (tag.name === 'plotArea') {
            let plotAreaRegion: ChartExChart['plotArea']['plotAreaRegion'] | undefined;
            const axes: ChartExAxis[] = [];
            const plotExt = r.children(
                ['plotAreaRegion', 'axis', 'spPr', 'extLst'],
                (child) => {
                    if (child.name === 'plotAreaRegion') {
                        const series: ChartExSeries[] = [];
                        const regionExt = r.children(
                            ['plotSurface', 'series', 'extLst'],
                            (item) => {
                                if (item.name === 'series') series.push(readSeries(r, item));
                            },
                            ['series'],
                        );
                        plotAreaRegion = { series, extLst: regionExt };
                    } else if (child.name === 'axis') axes.push(readAxis(r, child));
                },
                ['axis'],
            );
            plotArea = {
                plotAreaRegion: plotAreaRegion ?? r.fail('Missing <cx:plotAreaRegion>'),
                axes,
                extLst: plotExt,
            };
        } else if (tag.name === 'legend') legend = position(r, tag);
    });
    return { title, legend, extLst, plotArea: plotArea ?? r.fail('Missing <cx:plotArea>') };
}

/** 流式读取独立的 cx:chartSpace 部件。 @public */
export function parseChartExPart(part: Part): ChartExPart {
    const bytes = part.bytes();
    const path = part.path;
    return readXmlBytes(bytes, (xml) => {
        const r = new ChartExReader(xml, path);
        const root = xml.readRoot();
        if (root.name !== 'chartSpace' || root.namespace !== DRAWINGML_CHART_EX_NS)
            r.fail('Expected <cx:chartSpace>');
        const attrs = {
            version: root.attr('version'),
            featureList: root.attr('featureList'),
            fallbackImg: root.attr('fallbackImg'),
        };
        let chartData: ChartExChartData | undefined;
        let chart: ChartExChart | undefined;
        let dashboard: ChartExDashboard | undefined;
        const extLst = r.children(
            [
                'chartData',
                ['chart', 'dashboard'],
                'spPr',
                'txPr',
                'clrMapOvr',
                'fmtOvrs',
                'printSettings',
                'extLst',
            ],
            (tag) => {
                if (tag.name === 'chartData') chartData = readChartData(r);
                if (tag.name === 'chart') chart = readChart(r);
                if (tag.name === 'dashboard') dashboard = readDashboard(r, tag);
            },
        );
        const base = {
            ...attrs,
            extLst,
            path,
            rawPart: part,
            xmlDocument: createLazyXmlDocument(bytes),
            chartData: chartData ?? r.fail('Missing <cx:chartData>'),
        };
        if (chart) return { ...base, chart, dashboard: undefined };
        return {
            ...base,
            chart: undefined,
            dashboard: dashboard ?? r.fail('Missing <cx:chart> or <cx:dashboard>'),
        };
    });
}
