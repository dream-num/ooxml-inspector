import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { EMPTY_DIAGNOSTICS } from '../common/diagnostics.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { createLazyXmlDocument } from '../common/namespace.js';
import type { DrawingMlPartModel } from '../common/namespace.js';
import { parseUnsignedInt } from '../common/values.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingTextBody } from '../main/text-body.js';
import { readAxis } from './axis.js';
import type { ChartExAxis } from './axis.js';
import { readDataLabels } from './data-labels.js';
import type { ChartExDataLabels } from './data-labels.js';
import { readChartData, readDashboard, readText } from './data.js';
import type { ChartExChartData, ChartExDashboard, ChartExText } from './data.js';
import {
    readOffset,
    readShapeProperties,
    readShapeWithExtensions,
    readTextProperties,
} from './formatting.js';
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

/** 系列中的单点格式，idx 按原始声明保留。 @public */
export interface ChartExDataPoint {
    readonly idx: number;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** ChartEx 绘图表面，独立于绘图区的形状属性。 @public */
export interface ChartExPlotSurface {
    readonly spPr: DrawingShapeProperties | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** ChartEx 系列，不解引用 dataId 和 axisIds。 @public */
export interface ChartExSeries {
    readonly layoutId: (typeof layouts)[number];
    readonly hidden: boolean | undefined;
    readonly ownerIdx: number | undefined;
    readonly formatIdx: number | undefined;
    readonly uniqueId: string | undefined;
    readonly tx: ChartExText | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly dataPts: readonly ChartExDataPoint[];
    readonly dataLabels: ChartExDataLabels | undefined;
    readonly dataId: number | undefined;
    readonly layoutPr: ChartExLayoutProperties | undefined;
    readonly extLst: readonly DrawingExtension[];
    readonly axisIds: readonly ChartExAxisId[];
}

/** ChartEx 标题或图例的位置、格式和扩展。 @public */
export interface ChartExPosition {
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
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
        readonly spPr: DrawingShapeProperties | undefined;
        readonly extLst: readonly DrawingExtension[];
        readonly plotAreaRegion: {
            readonly plotSurface: ChartExPlotSurface | undefined;
            readonly extLst: readonly DrawingExtension[];
            readonly series: readonly ChartExSeries[];
        };
        readonly axes: readonly ChartExAxis[];
    };
}

/** MS-ODRAWXML 扩展图表部件。 @public */
export type ChartExPart = DrawingMlPartModel & {
    readonly extLst: readonly DrawingExtension[];
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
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
    let spPr: DrawingShapeProperties | undefined;
    const dataPts: ChartExDataPoint[] = [];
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
            if (child.name === 'spPr') spPr = readShapeProperties(r, child);
            if (child.name === 'dataPt') {
                dataPts.push({ idx: r.uint(child, 'idx'), ...readShapeWithExtensions(r) });
            }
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
    return { ...attrs, tx, spPr, dataPts, dataLabels, dataId, layoutPr, axisIds, extLst };
}

function readTitleOrLegend(
    r: ChartExReader,
    tag: XmlStartTag,
    onText?: (text: ChartExText) => void,
): ChartExPosition {
    let offset: ChartExPosition['offset'];
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    const order = ['spPr', 'txPr', 'offset', 'extLst'];
    if (onText) order.unshift('tx');
    const extLst = r.children(order, (child) => {
        if (child.name === 'tx') onText?.(readText(r));
        if (child.name === 'spPr') spPr = readShapeProperties(r, child);
        if (child.name === 'txPr') txPr = readTextProperties(r);
        if (child.name === 'offset') offset = readOffset(r, child);
    });
    return {
        pos: r.optionalEnum(tag, 'pos', ['l', 'r', 't', 'b']),
        align: r.optionalEnum(tag, 'align', ['min', 'ctr', 'max']),
        overlay: r.bool(tag, 'overlay'),
        spPr,
        txPr,
        offset,
        extLst,
    };
}

function readPlotAreaRegion(r: ChartExReader): ChartExChart['plotArea']['plotAreaRegion'] {
    let plotSurface: ChartExPlotSurface | undefined;
    const series: ChartExSeries[] = [];
    const extLst = r.children(
        ['plotSurface', 'series', 'extLst'],
        (tag) => {
            if (tag.name === 'plotSurface') plotSurface = readShapeWithExtensions(r);
            if (tag.name === 'series') series.push(readSeries(r, tag));
        },
        ['series'],
    );
    return { plotSurface, series, extLst };
}

function readPlotArea(r: ChartExReader): ChartExChart['plotArea'] {
    let plotAreaRegion: ChartExChart['plotArea']['plotAreaRegion'] | undefined;
    const axes: ChartExAxis[] = [];
    let spPr: DrawingShapeProperties | undefined;
    const extLst = r.children(
        ['plotAreaRegion', 'axis', 'spPr', 'extLst'],
        (tag) => {
            if (tag.name === 'plotAreaRegion') plotAreaRegion = readPlotAreaRegion(r);
            if (tag.name === 'axis') axes.push(readAxis(r, tag));
            if (tag.name === 'spPr') spPr = readShapeProperties(r, tag);
        },
        ['axis'],
    );
    return {
        plotAreaRegion: plotAreaRegion ?? r.fail('Missing <cx:plotAreaRegion>'),
        axes,
        spPr,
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
            const attrs = readTitleOrLegend(r, tag, (text) => {
                tx = text;
            });
            title = { ...attrs, tx };
        } else if (tag.name === 'plotArea') {
            plotArea = readPlotArea(r);
        } else if (tag.name === 'legend') legend = readTitleOrLegend(r, tag);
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
        let spPr: DrawingShapeProperties | undefined;
        let txPr: DrawingTextBody | undefined;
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
                if (tag.name === 'spPr') spPr = readShapeProperties(r, tag);
                if (tag.name === 'txPr') txPr = readTextProperties(r);
            },
        );
        const base = {
            ...attrs,
            spPr,
            txPr,
            extLst,
            path,
            rawPart: part,
            diagnostics: EMPTY_DIAGNOSTICS,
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
