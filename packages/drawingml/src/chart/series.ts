import type { XmlNode, XmlReader } from '@ooxml-inspector/xml';
import { DRAWINGML_CHART_NS, DRAWINGML_MAIN_NS } from '../common/namespace.js';
import {
    C15_NS,
    type ChartFilteredCategory,
    type ChartFilteredSerTx,
    type ChartFilteredValues,
    FILTER_URI,
    readFilteredCategory,
    readFilteredTx,
    readFilteredValues,
} from './filtered-data.js';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { DrawingMlError } from '../errors.js';
import { readDrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import { ChartParseContext } from './context.js';
import {
    readAxDataSource,
    readChartDataLabels,
    readChartDataPoint,
    readChartErrorBars,
    readChartMarker,
    readChartTrendline,
    readNumDataSource,
    readSerTx,
} from './data.js';
import type {
    ChartAxDataSource,
    ChartDataLabels,
    ChartDataPoint,
    ChartErrorBars,
    ChartMarker,
    ChartNumDataSource,
    ChartSerTx,
    ChartTrendline,
} from './data.js';
import { readSeriesExtLst } from './series-extensions.js';
import type { ChartSeriesExtension } from './series-extensions.js';
import { readChartPictureOptions } from './surface.js';
import type { ChartPictureOptions } from './surface.js';
import {
    readChartAxisId,
    readChartBoolean,
    readChartDouble,
    readChartEnum,
    readChartPercent,
    readChartUnsignedInt,
} from './values.js';
import type { ChartLines } from './values.js';

/**
 * 图表系列公共基座（`EG_SerShared`，ECMA-376 Part 1 §21.2.2）。
 * @public
 */
export interface ChartSeriesBase {
    readonly idx: number;
    readonly order: number;
    readonly tx: ChartSerTx | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly extLst: readonly ChartSeriesExtension[];
}

/**
 * 柱形/条形图系列（`CT_BarSer`）。
 * @public
 */
export interface ChartBarSeries extends ChartSeriesBase {
    readonly invertIfNegative: boolean | undefined;
    readonly pictureOptions: ChartPictureOptions | undefined;
    readonly dPts: readonly ChartDataPoint[];
    readonly dLbls: ChartDataLabels | undefined;
    readonly trendlines: readonly ChartTrendline[];
    readonly errBars: ChartErrorBars | undefined;
    readonly cat: ChartAxDataSource | undefined;
    readonly val: ChartNumDataSource | undefined;
    readonly shape:
        | 'cone'
        | 'coneToMax'
        | 'box'
        | 'cylinder'
        | 'pyramid'
        | 'pyramidToMax'
        | undefined;
}

/**
 * 折线/股价图系列（`CT_LineSer`）。
 * @public
 */
export interface ChartLineSeries extends ChartSeriesBase {
    readonly marker: ChartMarker | undefined;
    readonly dPts: readonly ChartDataPoint[];
    readonly dLbls: ChartDataLabels | undefined;
    readonly trendlines: readonly ChartTrendline[];
    readonly errBars: ChartErrorBars | undefined;
    readonly cat: ChartAxDataSource | undefined;
    readonly val: ChartNumDataSource | undefined;
    readonly smooth: boolean | undefined;
}

/**
 * 面积图系列（`CT_AreaSer`）。
 * @public
 */
export interface ChartAreaSeries extends ChartSeriesBase {
    readonly pictureOptions: ChartPictureOptions | undefined;
    readonly dPts: readonly ChartDataPoint[];
    readonly dLbls: ChartDataLabels | undefined;
    readonly trendlines: readonly ChartTrendline[];
    readonly errBars: readonly ChartErrorBars[];
    readonly cat: ChartAxDataSource | undefined;
    readonly val: ChartNumDataSource | undefined;
}

/**
 * 饼图/圆环图/复合饼图系列（`CT_PieSer`）。
 * @public
 */
export interface ChartPieSeries extends ChartSeriesBase {
    readonly explosion: number | undefined;
    readonly dPts: readonly ChartDataPoint[];
    readonly dLbls: ChartDataLabels | undefined;
    readonly cat: ChartAxDataSource | undefined;
    readonly val: ChartNumDataSource | undefined;
}

/**
 * 散点图系列（`CT_ScatterSer`）。
 * @public
 */
export interface ChartScatterSeries extends ChartSeriesBase {
    readonly marker: ChartMarker | undefined;
    readonly dPts: readonly ChartDataPoint[];
    readonly dLbls: ChartDataLabels | undefined;
    readonly trendlines: readonly ChartTrendline[];
    readonly errBars: readonly ChartErrorBars[];
    readonly xVal: ChartAxDataSource | undefined;
    readonly yVal: ChartNumDataSource | undefined;
    readonly smooth: boolean | undefined;
}

/**
 * 雷达图系列（`CT_RadarSer`）。
 * @public
 */
export interface ChartRadarSeries extends ChartSeriesBase {
    readonly marker: ChartMarker | undefined;
    readonly dPts: readonly ChartDataPoint[];
    readonly dLbls: ChartDataLabels | undefined;
    readonly cat: ChartAxDataSource | undefined;
    readonly val: ChartNumDataSource | undefined;
}

/**
 * 气泡图系列（`CT_BubbleSer`）。
 * @public
 */
export interface ChartBubbleSeries extends ChartSeriesBase {
    readonly invertIfNegative: boolean | undefined;
    readonly dPts: readonly ChartDataPoint[];
    readonly dLbls: ChartDataLabels | undefined;
    readonly trendlines: readonly ChartTrendline[];
    readonly errBars: readonly ChartErrorBars[];
    readonly xVal: ChartAxDataSource | undefined;
    readonly yVal: ChartNumDataSource | undefined;
    readonly bubbleSize: ChartNumDataSource | undefined;
    readonly bubble3D: boolean | undefined;
}

/**
 * 曲面图系列（`CT_SurfaceSer`）。
 * @public
 */
export interface ChartSurfaceSeries extends ChartSeriesBase {
    readonly cat: ChartAxDataSource | undefined;
    readonly val: ChartNumDataSource | undefined;
}

/**
 * 曲面图色带格式（`CT_BandFmt`）。未单独设置格式的色带可省略，idx 与数组下标可能不同。
 * @public
 */
export interface ChartBandFormat {
    readonly idx: number;
    readonly spPr: DrawingShapeProperties | undefined;
}

/**
 * 涨柱或跌柱的样式声明（ECMA-376 Part 1 §21.2.2.217、§21.2.2.51）。
 * @public
 */
export interface ChartUpDownBar {
    readonly spPr: DrawingShapeProperties | undefined;
}

/**
 * 折线图或股价图的涨跌柱（`<c:upDownBars>`，§21.2.2.218）。
 * @public
 */
export interface ChartUpDownBars {
    /** 整百分点。省略元素为 undefined，元素存在而省略 val 为 150。 */
    readonly gapWidth: number | undefined;
    readonly upBars: ChartUpDownBar | undefined;
    readonly downBars: ChartUpDownBar | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 保存在图表类型扩展中的筛选系列，独立于普通系列。引用也可通过 formulaRef 声明。
 * @public
 */
export interface ChartFilteredBarSeries extends Omit<ChartBarSeries, 'tx' | 'cat' | 'val'> {
    readonly tx: ChartFilteredSerTx | undefined;
    readonly cat: ChartFilteredCategory | undefined;
    readonly val: ChartFilteredValues | undefined;
}

/** 条形、柱形图及三维变体的图表类型扩展（MS-ODRAWXML §2.2.1.1）。 @public */
export type ChartBarPlotExtension =
    | DrawingExtension
    | {
          readonly type: 'filtering';
          readonly uri: string;
          readonly children: readonly (
              | { readonly type: 'filteredBarSeries'; readonly ser: ChartFilteredBarSeries }
              | { readonly type: 'unknown'; readonly node: XmlNode }
          )[];
      };

/**
 * 绘图区内的单个图表类型定义（覆盖 ECMA-376 `CT_PlotArea` 全部 16 种图表元素）。
 * @public
 */
export type ChartPlot =
    | {
          readonly type: 'barChart';
          readonly barDir: 'bar' | 'col';
          readonly grouping: 'percentStacked' | 'clustered' | 'standard' | 'stacked' | undefined;
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartBarSeries[];
          readonly extLst: readonly ChartBarPlotExtension[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly gapWidth: number | undefined;
          readonly overlap: number | undefined;
          readonly serLines: readonly ChartLines[];
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'bar3DChart';
          readonly barDir: 'bar' | 'col';
          readonly grouping: 'percentStacked' | 'clustered' | 'standard' | 'stacked' | undefined;
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartBarSeries[];
          readonly extLst: readonly ChartBarPlotExtension[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly gapWidth: number | undefined;
          readonly gapDepth: number | undefined;
          readonly shape:
              | 'cone'
              | 'coneToMax'
              | 'box'
              | 'cylinder'
              | 'pyramid'
              | 'pyramidToMax'
              | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'lineChart';
          readonly grouping: 'percentStacked' | 'standard' | 'stacked';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartLineSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly dropLines: ChartLines | undefined;
          readonly hiLowLines: ChartLines | undefined;
          readonly upDownBars: ChartUpDownBars | undefined;
          readonly marker: boolean | undefined;
          readonly smooth: boolean | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'line3DChart';
          readonly grouping: 'percentStacked' | 'standard' | 'stacked';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartLineSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly dropLines: ChartLines | undefined;
          readonly gapDepth: number | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'stockChart';
          readonly ser: readonly ChartLineSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly dropLines: ChartLines | undefined;
          readonly hiLowLines: ChartLines | undefined;
          readonly upDownBars: ChartUpDownBars | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'areaChart';
          readonly grouping: 'percentStacked' | 'standard' | 'stacked' | undefined;
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartAreaSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly dropLines: ChartLines | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'area3DChart';
          readonly grouping: 'percentStacked' | 'standard' | 'stacked' | undefined;
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartAreaSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly dropLines: ChartLines | undefined;
          readonly gapDepth: number | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'pieChart';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartPieSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly firstSliceAng: number | undefined;
      }
    | {
          readonly type: 'pie3DChart';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartPieSeries[];
          readonly dLbls: ChartDataLabels | undefined;
      }
    | {
          readonly type: 'doughnutChart';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartPieSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly firstSliceAng: number | undefined;
          readonly holeSize: number | undefined;
      }
    | {
          readonly type: 'ofPieChart';
          readonly ofPieType: 'pie' | 'bar';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartPieSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly gapWidth: number | undefined;
          readonly splitType: 'auto' | 'cust' | 'percent' | 'pos' | 'val' | undefined;
          readonly splitPos: number | undefined;
          readonly custSplit: readonly number[] | undefined;
          readonly secondPieSize: number | undefined;
          readonly serLines: readonly ChartLines[];
      }
    | {
          readonly type: 'scatterChart';
          readonly scatterStyle:
              | 'none'
              | 'line'
              | 'lineMarker'
              | 'marker'
              | 'smooth'
              | 'smoothMarker';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartScatterSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'radarChart';
          readonly radarStyle: 'standard' | 'marker' | 'filled';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartRadarSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'bubbleChart';
          readonly varyColors: boolean | undefined;
          readonly ser: readonly ChartBubbleSeries[];
          readonly dLbls: ChartDataLabels | undefined;
          readonly bubble3D: boolean | undefined;
          readonly bubbleScale: number | undefined;
          readonly showNegBubbles: boolean | undefined;
          readonly sizeRepresents: 'area' | 'w' | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'surfaceChart';
          readonly wireframe: boolean | undefined;
          readonly ser: readonly ChartSurfaceSeries[];
          readonly bandFmts: readonly ChartBandFormat[] | undefined;
          readonly axIds: readonly number[];
      }
    | {
          readonly type: 'surface3DChart';
          readonly wireframe: boolean | undefined;
          readonly ser: readonly ChartSurfaceSeries[];
          readonly bandFmts: readonly ChartBandFormat[] | undefined;
          readonly axIds: readonly number[];
      };

export const CHART_PLOT_TYPES = new Set<string>([
    'areaChart',
    'area3DChart',
    'lineChart',
    'line3DChart',
    'stockChart',
    'radarChart',
    'scatterChart',
    'pieChart',
    'pie3DChart',
    'doughnutChart',
    'barChart',
    'bar3DChart',
    'ofPieChart',
    'surfaceChart',
    'surface3DChart',
    'bubbleChart',
]);

const BAR_DIRS = new Set<string>(['bar', 'col']);
const BAR_GROUPINGS = new Set<string>(['percentStacked', 'clustered', 'standard', 'stacked']);
const GROUPINGS = new Set<string>(['percentStacked', 'standard', 'stacked']);
const SHAPES = new Set<string>(['cone', 'coneToMax', 'box', 'cylinder', 'pyramid', 'pyramidToMax']);
const OF_PIE_TYPES = new Set<string>(['pie', 'bar']);
const SPLIT_TYPES = new Set<string>(['auto', 'cust', 'percent', 'pos', 'val']);
const SCATTER_STYLES = new Set<string>([
    'none',
    'line',
    'lineMarker',
    'marker',
    'smooth',
    'smoothMarker',
]);
const RADAR_STYLES = new Set<string>(['standard', 'marker', 'filled']);
const SIZE_REPRESENTS = new Set<string>(['area', 'w']);

function makeSequencer(parentName: string, partPath: string, seriesContext?: ChartParseContext) {
    const seen = seriesContext ? new Set<string>() : undefined;
    let stage = 0;
    return {
        single(next: number, childName: string): void {
            if (seriesContext && seen) {
                if (seen.has(childName)) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:${childName}> in <c:ser> in ${partPath}`,
                        { path: partPath },
                    );
                }
                seen.add(childName);
                // 保留已读到的最高序位，后续越序元素分别报告。
                if (stage > next) {
                    seriesContext.warn(
                        'OUT_OF_ORDER_ELEMENT',
                        `Out-of-order <c:${childName}> in <c:ser> in ${partPath}`,
                        { element: childName },
                    );
                    return;
                }
            } else if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${childName}> in <c:${parentName}> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        },
        repeatable(next: number, childName: string): void {
            if (stage > next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Out-of-order <c:${childName}> in <c:${parentName}> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        },
        unexpected(childName: string): never {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected element <c:${childName}> in <c:${parentName}> in ${partPath}`,
                { path: partPath },
            );
        },
    };
}

function assertAxIdCount(
    chartType: string,
    axIds: readonly number[],
    min: number,
    max: number,
    partPath: string,
): void {
    if (axIds.length < min || axIds.length > max) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:${chartType}> requires between ${min} and ${max} <c:axId> elements (got ${axIds.length}) in ${partPath}`,
            { path: partPath },
        );
    }
}

function readBarSeries<TTx, TCat, TVal>(
    r: XmlReader,
    ctx: ChartParseContext,
    sources: { tx: () => TTx; cat: () => TCat; val: () => TVal },
) {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: TTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let invertIfNegative: boolean | undefined;
    let pictureOptions: ChartPictureOptions | undefined;
    const dPts: ChartDataPoint[] = [];
    let dLbls: ChartDataLabels | undefined;
    const trendlines: ChartTrendline[] = [];
    let errBars: ChartErrorBars | undefined;
    let cat: TCat | undefined;
    let val: TVal | undefined;
    let shape: ChartBarSeries['shape'];
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = sources.tx();
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'invertIfNegative':
                seq.single(5, child.name);
                invertIfNegative = readChartBoolean(child, '<c:invertIfNegative>', partPath);
                return;
            case 'pictureOptions':
                seq.single(6, child.name);
                pictureOptions = readChartPictureOptions(r, cNs, partPath);
                return;
            case 'dPt':
                seq.repeatable(7, child.name);
                dPts.push(readChartDataPoint(r, cNs, dmlNs, partPath));
                return;
            case 'dLbls':
                seq.single(8, child.name);
                dLbls = readChartDataLabels(r, ctx);
                return;
            case 'trendline':
                seq.repeatable(9, child.name);
                trendlines.push(readChartTrendline(r, cNs, dmlNs, partPath));
                return;
            case 'errBars':
                seq.single(10, child.name);
                errBars = readChartErrorBars(r, cNs, dmlNs, partPath);
                return;
            case 'cat':
                seq.single(11, child.name);
                cat = sources.cat();
                return;
            case 'val':
                seq.single(12, child.name);
                val = sources.val();
                return;
            case 'shape':
                seq.single(13, child.name);
                shape = readChartEnum(child, SHAPES, '<c:shape>', partPath, 'box');
                return;
            case 'extLst':
                seq.single(14, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath, 'bar');
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Bar <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        idx,
        order,
        tx,
        spPr,
        invertIfNegative,
        pictureOptions,
        dPts,
        dLbls,
        trendlines,
        errBars,
        cat,
        val,
        shape,
        extLst,
    };
}

function readFilteredBarSeries(r: XmlReader, ctx: ChartParseContext): ChartFilteredBarSeries {
    const path = ctx.path;
    // c15 扩展导入 Transitional 图表架构，与宿主的变体无关。
    const nested = ctx.isStrict
        ? new ChartParseContext(DRAWINGML_CHART_NS, DRAWINGML_MAIN_NS, false, path)
        : ctx;
    let ser: ChartFilteredBarSeries | undefined;
    r.readChildren((child) => {
        if (ser || child.namespace !== C15_NS || child.name !== 'ser')
            throw new DrawingMlError(
                'INVALID_CHART',
                `Expected a single c15:ser in filteredBarSeries in ${path}`,
                { path },
            );
        ser = readBarSeries(r, nested, {
            tx: () => readFilteredTx(r, path),
            cat: () => readFilteredCategory(r, path),
            val: () => readFilteredValues(r, path),
        });
    });
    if (!ser)
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing c15:ser in filteredBarSeries in ${path}`,
            { path },
        );
    if (nested !== ctx) {
        for (const d of nested.diagnostics()) ctx.warn(d.code, d.message, d);
    }
    return ser;
}

function readBarPlotExtensions(
    r: XmlReader,
    ctx: ChartParseContext,
): readonly ChartBarPlotExtension[] {
    type Filter = Extract<ChartBarPlotExtension, { type: 'filtering' }>;
    return readDrawingExtLst<Filter>(r, ctx.cNs, false, 'INVALID_CHART', ctx.path, (uri) => {
        if (uri.toUpperCase() !== FILTER_URI) return undefined;
        const children: Filter['children'][number][] = [];
        r.readChildren((t) => {
            if (t.namespace === C15_NS && t.name === 'filteredBarSeries')
                children.push({ type: t.name, ser: readFilteredBarSeries(r, ctx) });
            else children.push({ type: 'unknown', node: r.readNode() });
        });
        return { type: 'filtering', uri, children };
    });
}

function readLineSeries(r: XmlReader, ctx: ChartParseContext): ChartLineSeries {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: ChartSerTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let marker: ChartMarker | undefined;
    const dPts: ChartDataPoint[] = [];
    let dLbls: ChartDataLabels | undefined;
    const trendlines: ChartTrendline[] = [];
    let errBars: ChartErrorBars | undefined;
    let cat: ChartAxDataSource | undefined;
    let val: ChartNumDataSource | undefined;
    let smooth: boolean | undefined;
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = readSerTx(r, cNs, partPath);
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'marker':
                seq.single(5, child.name);
                marker = readChartMarker(r, cNs, dmlNs, partPath);
                return;
            case 'dPt':
                seq.repeatable(6, child.name);
                dPts.push(readChartDataPoint(r, cNs, dmlNs, partPath));
                return;
            case 'dLbls':
                seq.single(7, child.name);
                dLbls = readChartDataLabels(r, ctx);
                return;
            case 'trendline':
                seq.repeatable(8, child.name);
                trendlines.push(readChartTrendline(r, cNs, dmlNs, partPath));
                return;
            case 'errBars':
                seq.single(9, child.name);
                errBars = readChartErrorBars(r, cNs, dmlNs, partPath);
                return;
            case 'cat':
                seq.single(10, child.name);
                cat = readAxDataSource(r, cNs, 'cat', partPath);
                return;
            case 'val':
                seq.single(11, child.name);
                val = readNumDataSource(r, cNs, 'val', partPath);
                return;
            case 'smooth':
                seq.single(12, child.name);
                smooth = readChartBoolean(child, '<c:smooth>', partPath);
                return;
            case 'extLst':
                seq.single(13, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath);
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Line <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        idx,
        order,
        tx,
        spPr,
        marker,
        dPts,
        dLbls,
        trendlines,
        errBars,
        cat,
        val,
        smooth,
        extLst,
    };
}

function readAreaSeries(r: XmlReader, ctx: ChartParseContext): ChartAreaSeries {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: ChartSerTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let pictureOptions: ChartPictureOptions | undefined;
    const dPts: ChartDataPoint[] = [];
    let dLbls: ChartDataLabels | undefined;
    const trendlines: ChartTrendline[] = [];
    const errBars: ChartErrorBars[] = [];
    let cat: ChartAxDataSource | undefined;
    let val: ChartNumDataSource | undefined;
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = readSerTx(r, cNs, partPath);
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'pictureOptions':
                seq.single(5, child.name);
                pictureOptions = readChartPictureOptions(r, cNs, partPath);
                return;
            case 'dPt':
                seq.repeatable(6, child.name);
                dPts.push(readChartDataPoint(r, cNs, dmlNs, partPath));
                return;
            case 'dLbls':
                seq.single(7, child.name);
                dLbls = readChartDataLabels(r, ctx);
                return;
            case 'trendline':
                seq.repeatable(8, child.name);
                trendlines.push(readChartTrendline(r, cNs, dmlNs, partPath));
                return;
            case 'errBars':
                seq.repeatable(9, child.name);
                if (errBars.length >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Area <c:ser> allows at most 2 <c:errBars> elements in ${partPath}`,
                        { path: partPath },
                    );
                }
                errBars.push(readChartErrorBars(r, cNs, dmlNs, partPath));
                return;
            case 'cat':
                seq.single(10, child.name);
                cat = readAxDataSource(r, cNs, 'cat', partPath);
                return;
            case 'val':
                seq.single(11, child.name);
                val = readNumDataSource(r, cNs, 'val', partPath);
                return;
            case 'extLst':
                seq.single(12, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath);
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Area <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        idx,
        order,
        tx,
        spPr,
        pictureOptions,
        dPts,
        dLbls,
        trendlines,
        errBars,
        cat,
        val,
        extLst,
    };
}

function readPieSeries(r: XmlReader, ctx: ChartParseContext): ChartPieSeries {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: ChartSerTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let explosion: number | undefined;
    const dPts: ChartDataPoint[] = [];
    let dLbls: ChartDataLabels | undefined;
    let cat: ChartAxDataSource | undefined;
    let val: ChartNumDataSource | undefined;
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = readSerTx(r, cNs, partPath);
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'explosion':
                seq.single(5, child.name);
                explosion = readChartUnsignedInt(child, '<c:explosion>', partPath);
                return;
            case 'dPt':
                seq.repeatable(6, child.name);
                dPts.push(readChartDataPoint(r, cNs, dmlNs, partPath));
                return;
            case 'dLbls':
                seq.single(7, child.name);
                dLbls = readChartDataLabels(r, ctx);
                return;
            case 'cat':
                seq.single(8, child.name);
                cat = readAxDataSource(r, cNs, 'cat', partPath);
                return;
            case 'val':
                seq.single(9, child.name);
                val = readNumDataSource(r, cNs, 'val', partPath);
                return;
            case 'extLst':
                seq.single(10, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath);
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Pie <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, order, tx, spPr, explosion, dPts, dLbls, cat, val, extLst };
}

function readScatterSeries(r: XmlReader, ctx: ChartParseContext): ChartScatterSeries {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: ChartSerTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let marker: ChartMarker | undefined;
    const dPts: ChartDataPoint[] = [];
    let dLbls: ChartDataLabels | undefined;
    const trendlines: ChartTrendline[] = [];
    const errBars: ChartErrorBars[] = [];
    let xVal: ChartAxDataSource | undefined;
    let yVal: ChartNumDataSource | undefined;
    let smooth: boolean | undefined;
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = readSerTx(r, cNs, partPath);
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'marker':
                seq.single(5, child.name);
                marker = readChartMarker(r, cNs, dmlNs, partPath);
                return;
            case 'dPt':
                seq.repeatable(6, child.name);
                dPts.push(readChartDataPoint(r, cNs, dmlNs, partPath));
                return;
            case 'dLbls':
                seq.single(7, child.name);
                dLbls = readChartDataLabels(r, ctx);
                return;
            case 'trendline':
                seq.repeatable(8, child.name);
                trendlines.push(readChartTrendline(r, cNs, dmlNs, partPath));
                return;
            case 'errBars':
                seq.repeatable(9, child.name);
                if (errBars.length >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Scatter <c:ser> allows at most 2 <c:errBars> elements in ${partPath}`,
                        { path: partPath },
                    );
                }
                errBars.push(readChartErrorBars(r, cNs, dmlNs, partPath));
                return;
            case 'xVal':
                seq.single(10, child.name);
                xVal = readAxDataSource(r, cNs, 'xVal', partPath);
                return;
            case 'yVal':
                seq.single(11, child.name);
                yVal = readNumDataSource(r, cNs, 'yVal', partPath);
                return;
            case 'smooth':
                seq.single(12, child.name);
                smooth = readChartBoolean(child, '<c:smooth>', partPath);
                return;
            case 'extLst':
                seq.single(13, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath);
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Scatter <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        idx,
        order,
        tx,
        spPr,
        marker,
        dPts,
        dLbls,
        trendlines,
        errBars,
        xVal,
        yVal,
        smooth,
        extLst,
    };
}

function readRadarSeries(r: XmlReader, ctx: ChartParseContext): ChartRadarSeries {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: ChartSerTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let marker: ChartMarker | undefined;
    const dPts: ChartDataPoint[] = [];
    let dLbls: ChartDataLabels | undefined;
    let cat: ChartAxDataSource | undefined;
    let val: ChartNumDataSource | undefined;
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = readSerTx(r, cNs, partPath);
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'marker':
                seq.single(5, child.name);
                marker = readChartMarker(r, cNs, dmlNs, partPath);
                return;
            case 'dPt':
                seq.repeatable(6, child.name);
                dPts.push(readChartDataPoint(r, cNs, dmlNs, partPath));
                return;
            case 'dLbls':
                seq.single(7, child.name);
                dLbls = readChartDataLabels(r, ctx);
                return;
            case 'cat':
                seq.single(8, child.name);
                cat = readAxDataSource(r, cNs, 'cat', partPath);
                return;
            case 'val':
                seq.single(9, child.name);
                val = readNumDataSource(r, cNs, 'val', partPath);
                return;
            case 'extLst':
                seq.single(10, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath);
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Radar <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, order, tx, spPr, marker, dPts, dLbls, cat, val, extLst };
}

function readBubbleSeries(r: XmlReader, ctx: ChartParseContext): ChartBubbleSeries {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: ChartSerTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let invertIfNegative: boolean | undefined;
    const dPts: ChartDataPoint[] = [];
    let dLbls: ChartDataLabels | undefined;
    const trendlines: ChartTrendline[] = [];
    const errBars: ChartErrorBars[] = [];
    let xVal: ChartAxDataSource | undefined;
    let yVal: ChartNumDataSource | undefined;
    let bubbleSize: ChartNumDataSource | undefined;
    let bubble3D: boolean | undefined;
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = readSerTx(r, cNs, partPath);
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'invertIfNegative':
                seq.single(5, child.name);
                invertIfNegative = readChartBoolean(child, '<c:invertIfNegative>', partPath);
                return;
            case 'dPt':
                seq.repeatable(6, child.name);
                dPts.push(readChartDataPoint(r, cNs, dmlNs, partPath));
                return;
            case 'dLbls':
                seq.single(7, child.name);
                dLbls = readChartDataLabels(r, ctx);
                return;
            case 'trendline':
                seq.repeatable(8, child.name);
                trendlines.push(readChartTrendline(r, cNs, dmlNs, partPath));
                return;
            case 'errBars':
                seq.repeatable(9, child.name);
                if (errBars.length >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Bubble <c:ser> allows at most 2 <c:errBars> elements in ${partPath}`,
                        { path: partPath },
                    );
                }
                errBars.push(readChartErrorBars(r, cNs, dmlNs, partPath));
                return;
            case 'xVal':
                seq.single(10, child.name);
                xVal = readAxDataSource(r, cNs, 'xVal', partPath);
                return;
            case 'yVal':
                seq.single(11, child.name);
                yVal = readNumDataSource(r, cNs, 'yVal', partPath);
                return;
            case 'bubbleSize':
                seq.single(12, child.name);
                bubbleSize = readNumDataSource(r, cNs, 'bubbleSize', partPath);
                return;
            case 'bubble3D':
                seq.single(13, child.name);
                bubble3D = readChartBoolean(child, '<c:bubble3D>', partPath);
                return;
            case 'extLst':
                seq.single(14, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath, 'bubble');
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Bubble <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        idx,
        order,
        tx,
        spPr,
        invertIfNegative,
        dPts,
        dLbls,
        trendlines,
        errBars,
        xVal,
        yVal,
        bubbleSize,
        bubble3D,
        extLst,
    };
}

function readSurfaceSeries(r: XmlReader, ctx: ChartParseContext): ChartSurfaceSeries {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let order: number | undefined;
    let tx: ChartSerTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let cat: ChartAxDataSource | undefined;
    let val: ChartNumDataSource | undefined;
    let extLst: readonly ChartSeriesExtension[] = [];
    const seq = makeSequencer('ser', partPath, ctx);

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'idx':
                seq.single(1, child.name);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'order':
                seq.single(2, child.name);
                order = readChartUnsignedInt(child, '<c:order>', partPath);
                return;
            case 'tx':
                seq.single(3, child.name);
                tx = readSerTx(r, cNs, partPath);
                return;
            case 'spPr':
                seq.single(4, child.name);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'cat':
                seq.single(5, child.name);
                cat = readAxDataSource(r, cNs, 'cat', partPath);
                return;
            case 'val':
                seq.single(6, child.name);
                val = readNumDataSource(r, cNs, 'val', partPath);
                return;
            case 'extLst':
                seq.single(7, child.name);
                extLst = readSeriesExtLst(r, cNs, partPath);
                return;
            default:
                seq.unexpected(child.name);
        }
    });

    if (idx === undefined || order === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Surface <c:ser> requires <c:idx> and <c:order> in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, order, tx, spPr, cat, val, extLst };
}

function readBandFormats(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartBandFormat[] {
    const bands: ChartBandFormat[] = [];
    r.readChildren((band) => {
        if (band.namespace !== cNs) {
            return;
        }
        if (band.name !== 'bandFmt') {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected element <c:${band.name}> in <c:bandFmts> in ${partPath}`,
                { path: partPath },
            );
        }
        let idx: number | undefined;
        let spPr: DrawingShapeProperties | undefined;
        const seq = makeSequencer('bandFmt', partPath);
        r.readChildren((child) => {
            if (child.namespace !== cNs) {
                return;
            }
            switch (child.name) {
                case 'idx':
                    seq.single(1, child.name);
                    idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                    return;
                case 'spPr':
                    seq.single(2, child.name);
                    spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                    return;
                default:
                    seq.unexpected(child.name);
            }
        });
        if (idx === undefined) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Missing <c:idx> in <c:bandFmt> in ${partPath}`,
                { path: partPath },
            );
        }
        bands.push({ idx, spPr });
    });
    return bands;
}

// CT_ChartLines 与 CT_UpDownBar 都只允许一个可省略的 spPr。
function readChartLineOrBarStyle(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
    parent: string,
) {
    let spPr: DrawingShapeProperties | undefined;
    const seq = makeSequencer(parent, partPath);
    r.readChildren((child) => {
        if (child.namespace !== cNs) return;
        if (child.name !== 'spPr') seq.unexpected(child.name);
        seq.single(1, child.name);
        spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
    });
    return { spPr };
}

function readUpDownBars(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    isStrict: boolean,
    partPath: string,
): ChartUpDownBars {
    let gapWidth: number | undefined;
    let upBars: ChartUpDownBar | undefined;
    let downBars: ChartUpDownBar | undefined;
    let extLst: readonly DrawingExtension[] = [];
    const seq = makeSequencer('upDownBars', partPath);
    r.readChildren((child) => {
        if (child.namespace !== cNs) return;
        switch (child.name) {
            case 'gapWidth': {
                seq.single(1, child.name);
                const raw = child.attr('val');
                if (raw === undefined) gapWidth = 150;
                else if (!isStrict && !raw.includes('%'))
                    gapWidth = readChartUnsignedInt(child, '<c:gapWidth>', partPath, 0, 500);
                else if (/^[0-9]+%$/.test(raw))
                    gapWidth = readChartPercent(child, isStrict, '<c:gapWidth>', partPath, 0, 500);
                else
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Expected percentage on <c:gapWidth> in ${partPath}`,
                        { path: partPath },
                    );
                r.readChildren((nested) => {
                    if (nested.namespace === cNs)
                        throw new DrawingMlError(
                            'INVALID_CHART',
                            `Unexpected <c:${nested.name}> in <c:gapWidth> in ${partPath}`,
                            { path: partPath },
                        );
                });
                return;
            }
            case 'upBars':
                seq.single(2, child.name);
                upBars = readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name);
                return;
            case 'downBars':
                seq.single(3, child.name);
                downBars = readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name);
                return;
            case 'extLst':
                seq.single(4, child.name);
                extLst = readDrawingExtLst(r, cNs, false, 'INVALID_CHART', partPath);
                return;
            default:
                seq.unexpected(child.name);
        }
    });
    return { gapWidth, upBars, downBars, extLst };
}

export function readChartPlot(
    r: XmlReader,
    chartType: ChartPlot['type'],
    ctx: ChartParseContext,
): ChartPlot {
    const { cNs, dmlNs, isStrict, path: partPath } = ctx;
    const seq = makeSequencer(chartType, partPath);

    switch (chartType) {
        case 'barChart':
        case 'bar3DChart': {
            let barDir: 'bar' | 'col' | undefined;
            let grouping: 'percentStacked' | 'clustered' | 'standard' | 'stacked' | undefined;
            let varyColors: boolean | undefined;
            const ser: ChartBarSeries[] = [];
            let extLst: readonly ChartBarPlotExtension[] = [];
            let dLbls: ChartDataLabels | undefined;
            let gapWidth: number | undefined;
            let gapDepth: number | undefined;
            let overlap: number | undefined;
            const serLines: ChartLines[] = [];
            let shape: ChartBarSeries['shape'];
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'barDir':
                        seq.single(1, child.name);
                        barDir = readChartEnum(child, BAR_DIRS, '<c:barDir>', partPath, 'col');
                        return;
                    case 'grouping':
                        seq.single(2, child.name);
                        grouping = readChartEnum(
                            child,
                            BAR_GROUPINGS,
                            '<c:grouping>',
                            partPath,
                            'clustered',
                        );
                        return;
                    case 'varyColors':
                        seq.single(3, child.name);
                        varyColors = readChartBoolean(child, '<c:varyColors>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(4, child.name);
                        ser.push(
                            readBarSeries(r, ctx, {
                                tx: () => readSerTx(r, cNs, partPath),
                                cat: () => readAxDataSource(r, cNs, 'cat', partPath),
                                val: () => readNumDataSource(r, cNs, 'val', partPath),
                            }),
                        );
                        return;
                    case 'dLbls':
                        seq.single(5, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'gapWidth':
                        seq.single(6, child.name);
                        gapWidth = readChartPercent(
                            child,
                            isStrict,
                            '<c:gapWidth>',
                            partPath,
                            0,
                            500,
                            150,
                        );
                        return;
                    case 'overlap':
                        if (chartType !== 'barChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(7, child.name);
                        overlap = readChartPercent(
                            child,
                            isStrict,
                            '<c:overlap>',
                            partPath,
                            -100,
                            100,
                            0,
                        );
                        return;
                    case 'serLines':
                        if (chartType !== 'barChart') {
                            seq.unexpected(child.name);
                        }
                        seq.repeatable(8, child.name);
                        serLines.push(readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name));
                        return;
                    case 'gapDepth':
                        if (chartType !== 'bar3DChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(7, child.name);
                        gapDepth = readChartPercent(
                            child,
                            isStrict,
                            '<c:gapDepth>',
                            partPath,
                            0,
                            500,
                            150,
                        );
                        return;
                    case 'shape':
                        if (chartType !== 'bar3DChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(8, child.name);
                        shape = readChartEnum(child, SHAPES, '<c:shape>', partPath, 'box');
                        return;
                    case 'axId':
                        seq.repeatable(9, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(10, child.name);
                        extLst = readBarPlotExtensions(r, ctx);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (barDir === undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `<c:${chartType}> requires <c:barDir> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (chartType === 'barChart') {
                assertAxIdCount(chartType, axIds, 2, 2, partPath);
                return {
                    type: 'barChart',
                    barDir,
                    grouping,
                    varyColors,
                    ser,
                    dLbls,
                    gapWidth,
                    overlap,
                    serLines,
                    axIds,
                    extLst,
                };
            }
            assertAxIdCount(chartType, axIds, 2, 3, partPath);
            return {
                type: 'bar3DChart',
                barDir,
                grouping,
                varyColors,
                ser,
                dLbls,
                gapWidth,
                gapDepth,
                shape,
                axIds,
                extLst,
            };
        }

        case 'lineChart':
        case 'line3DChart': {
            let grouping: 'percentStacked' | 'standard' | 'stacked' | undefined;
            let varyColors: boolean | undefined;
            const ser: ChartLineSeries[] = [];
            let dLbls: ChartDataLabels | undefined;
            let dropLines: ChartLines | undefined;
            let hiLowLines: ChartLines | undefined;
            let upDownBars: ChartUpDownBars | undefined;
            let marker: boolean | undefined;
            let smooth: boolean | undefined;
            let gapDepth: number | undefined;
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'grouping':
                        seq.single(1, child.name);
                        grouping = readChartEnum(
                            child,
                            GROUPINGS,
                            '<c:grouping>',
                            partPath,
                            'standard',
                        );
                        return;
                    case 'varyColors':
                        seq.single(2, child.name);
                        varyColors = readChartBoolean(child, '<c:varyColors>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(3, child.name);
                        ser.push(readLineSeries(r, ctx));
                        return;
                    case 'dLbls':
                        seq.single(4, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'dropLines':
                        seq.single(5, child.name);
                        dropLines = readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name);
                        return;
                    case 'hiLowLines':
                        if (chartType !== 'lineChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(6, child.name);
                        hiLowLines = readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name);
                        return;
                    case 'upDownBars':
                        if (chartType !== 'lineChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(7, child.name);
                        upDownBars = readUpDownBars(r, cNs, dmlNs, isStrict, partPath);
                        return;
                    case 'marker':
                        if (chartType !== 'lineChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(8, child.name);
                        marker = readChartBoolean(child, '<c:marker>', partPath);
                        return;
                    case 'smooth':
                        if (chartType !== 'lineChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(9, child.name);
                        smooth = readChartBoolean(child, '<c:smooth>', partPath);
                        return;
                    case 'gapDepth':
                        if (chartType !== 'line3DChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(6, child.name);
                        gapDepth = readChartPercent(
                            child,
                            isStrict,
                            '<c:gapDepth>',
                            partPath,
                            0,
                            500,
                            150,
                        );
                        return;
                    case 'axId':
                        seq.repeatable(10, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(11, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (grouping === undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `<c:${chartType}> requires <c:grouping> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (chartType === 'lineChart') {
                assertAxIdCount(chartType, axIds, 2, 2, partPath);
                return {
                    type: 'lineChart',
                    grouping,
                    varyColors,
                    ser,
                    dLbls,
                    dropLines,
                    hiLowLines,
                    upDownBars,
                    marker,
                    smooth,
                    axIds,
                };
            }
            assertAxIdCount(chartType, axIds, 3, 3, partPath);
            return {
                type: 'line3DChart',
                grouping,
                varyColors,
                ser,
                dLbls,
                dropLines,
                gapDepth,
                axIds,
            };
        }

        case 'stockChart': {
            const ser: ChartLineSeries[] = [];
            let dLbls: ChartDataLabels | undefined;
            let dropLines: ChartLines | undefined;
            let hiLowLines: ChartLines | undefined;
            let upDownBars: ChartUpDownBars | undefined;
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'ser':
                        seq.repeatable(1, child.name);
                        ser.push(readLineSeries(r, ctx));
                        return;
                    case 'dLbls':
                        seq.single(2, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'dropLines':
                        seq.single(3, child.name);
                        dropLines = readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name);
                        return;
                    case 'hiLowLines':
                        seq.single(4, child.name);
                        hiLowLines = readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name);
                        return;
                    case 'upDownBars':
                        seq.single(5, child.name);
                        upDownBars = readUpDownBars(r, cNs, dmlNs, isStrict, partPath);
                        return;
                    case 'axId':
                        seq.repeatable(6, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(7, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (ser.length < 3 || ser.length > 4) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `<c:stockChart> requires 3 or 4 <c:ser> elements (got ${ser.length}) in ${partPath}`,
                    { path: partPath },
                );
            }
            assertAxIdCount(chartType, axIds, 2, 2, partPath);
            return { type: 'stockChart', ser, dLbls, dropLines, hiLowLines, upDownBars, axIds };
        }

        case 'areaChart':
        case 'area3DChart': {
            let grouping: 'percentStacked' | 'standard' | 'stacked' | undefined;
            let varyColors: boolean | undefined;
            const ser: ChartAreaSeries[] = [];
            let dLbls: ChartDataLabels | undefined;
            let dropLines: ChartLines | undefined;
            let gapDepth: number | undefined;
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'grouping':
                        seq.single(1, child.name);
                        grouping = readChartEnum(
                            child,
                            GROUPINGS,
                            '<c:grouping>',
                            partPath,
                            'standard',
                        );
                        return;
                    case 'varyColors':
                        seq.single(2, child.name);
                        varyColors = readChartBoolean(child, '<c:varyColors>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(3, child.name);
                        ser.push(readAreaSeries(r, ctx));
                        return;
                    case 'dLbls':
                        seq.single(4, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'dropLines':
                        seq.single(5, child.name);
                        dropLines = readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name);
                        return;
                    case 'gapDepth':
                        if (chartType !== 'area3DChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(6, child.name);
                        gapDepth = readChartPercent(
                            child,
                            isStrict,
                            '<c:gapDepth>',
                            partPath,
                            0,
                            500,
                            150,
                        );
                        return;
                    case 'axId':
                        seq.repeatable(7, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(8, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (chartType === 'areaChart') {
                assertAxIdCount(chartType, axIds, 2, 2, partPath);
                return { type: 'areaChart', grouping, varyColors, ser, dLbls, dropLines, axIds };
            }
            assertAxIdCount(chartType, axIds, 2, 3, partPath);
            return {
                type: 'area3DChart',
                grouping,
                varyColors,
                ser,
                dLbls,
                dropLines,
                gapDepth,
                axIds,
            };
        }

        case 'pieChart':
        case 'pie3DChart':
        case 'doughnutChart':
        case 'ofPieChart': {
            let ofPieType: 'pie' | 'bar' | undefined;
            let varyColors: boolean | undefined;
            const ser: ChartPieSeries[] = [];
            let dLbls: ChartDataLabels | undefined;
            let firstSliceAng: number | undefined;
            let holeSize: number | undefined;
            let gapWidth: number | undefined;
            let splitType: 'auto' | 'cust' | 'percent' | 'pos' | 'val' | undefined;
            let splitPos: number | undefined;
            let custSplit: readonly number[] | undefined;
            let secondPieSize: number | undefined;
            const serLines: ChartLines[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'ofPieType':
                        if (chartType !== 'ofPieChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(1, child.name);
                        ofPieType = readChartEnum(
                            child,
                            OF_PIE_TYPES,
                            '<c:ofPieType>',
                            partPath,
                            'pie',
                        );
                        return;
                    case 'varyColors':
                        seq.single(2, child.name);
                        varyColors = readChartBoolean(child, '<c:varyColors>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(3, child.name);
                        ser.push(readPieSeries(r, ctx));
                        return;
                    case 'dLbls':
                        seq.single(4, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'firstSliceAng':
                        if (chartType !== 'pieChart' && chartType !== 'doughnutChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(5, child.name);
                        firstSliceAng = readChartUnsignedInt(
                            child,
                            '<c:firstSliceAng>',
                            partPath,
                            0,
                            360,
                            0,
                        );
                        return;
                    case 'holeSize':
                        if (chartType !== 'doughnutChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(6, child.name);
                        holeSize = readChartPercent(
                            child,
                            isStrict,
                            '<c:holeSize>',
                            partPath,
                            1,
                            90,
                            10,
                        );
                        return;
                    case 'gapWidth':
                        if (chartType !== 'ofPieChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(5, child.name);
                        gapWidth = readChartPercent(
                            child,
                            isStrict,
                            '<c:gapWidth>',
                            partPath,
                            0,
                            500,
                            150,
                        );
                        return;
                    case 'splitType':
                        if (chartType !== 'ofPieChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(6, child.name);
                        splitType = readChartEnum(
                            child,
                            SPLIT_TYPES,
                            '<c:splitType>',
                            partPath,
                            'auto',
                        );
                        return;
                    case 'splitPos':
                        if (chartType !== 'ofPieChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(7, child.name);
                        splitPos = readChartDouble(child, '<c:splitPos>', partPath);
                        return;
                    case 'custSplit': {
                        if (chartType !== 'ofPieChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(8, child.name);
                        const pts: number[] = [];
                        r.readChildren((sub) => {
                            if (sub.namespace !== cNs) {
                                return;
                            }
                            if (sub.name !== 'secondPiePt') {
                                throw new DrawingMlError(
                                    'INVALID_CHART',
                                    `Unexpected element <c:${sub.name}> in <c:custSplit> in ${partPath}`,
                                    { path: partPath },
                                );
                            }
                            pts.push(readChartUnsignedInt(sub, '<c:secondPiePt>', partPath));
                        });
                        custSplit = pts;
                        return;
                    }
                    case 'secondPieSize':
                        if (chartType !== 'ofPieChart') {
                            seq.unexpected(child.name);
                        }
                        seq.single(9, child.name);
                        secondPieSize = readChartPercent(
                            child,
                            isStrict,
                            '<c:secondPieSize>',
                            partPath,
                            5,
                            200,
                            75,
                        );
                        return;
                    case 'serLines':
                        if (chartType !== 'ofPieChart') {
                            seq.unexpected(child.name);
                        }
                        seq.repeatable(10, child.name);
                        serLines.push(readChartLineOrBarStyle(r, cNs, dmlNs, partPath, child.name));
                        return;
                    case 'extLst':
                        seq.single(11, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (chartType === 'pieChart') {
                return { type: 'pieChart', varyColors, ser, dLbls, firstSliceAng };
            }
            if (chartType === 'pie3DChart') {
                return { type: 'pie3DChart', varyColors, ser, dLbls };
            }
            if (chartType === 'doughnutChart') {
                return { type: 'doughnutChart', varyColors, ser, dLbls, firstSliceAng, holeSize };
            }
            if (ofPieType === undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `<c:ofPieChart> requires <c:ofPieType> in ${partPath}`,
                    { path: partPath },
                );
            }
            return {
                type: 'ofPieChart',
                ofPieType,
                varyColors,
                ser,
                dLbls,
                gapWidth,
                splitType,
                splitPos,
                custSplit,
                secondPieSize,
                serLines,
            };
        }

        case 'scatterChart': {
            let scatterStyle:
                | 'none'
                | 'line'
                | 'lineMarker'
                | 'marker'
                | 'smooth'
                | 'smoothMarker'
                | undefined;
            let varyColors: boolean | undefined;
            const ser: ChartScatterSeries[] = [];
            let dLbls: ChartDataLabels | undefined;
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'scatterStyle':
                        seq.single(1, child.name);
                        scatterStyle = readChartEnum(
                            child,
                            SCATTER_STYLES,
                            '<c:scatterStyle>',
                            partPath,
                            'marker',
                        );
                        return;
                    case 'varyColors':
                        seq.single(2, child.name);
                        varyColors = readChartBoolean(child, '<c:varyColors>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(3, child.name);
                        ser.push(readScatterSeries(r, ctx));
                        return;
                    case 'dLbls':
                        seq.single(4, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'axId':
                        seq.repeatable(5, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(6, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (scatterStyle === undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `<c:scatterChart> requires <c:scatterStyle> in ${partPath}`,
                    { path: partPath },
                );
            }
            assertAxIdCount(chartType, axIds, 2, 2, partPath);
            return { type: 'scatterChart', scatterStyle, varyColors, ser, dLbls, axIds };
        }

        case 'radarChart': {
            let radarStyle: 'standard' | 'marker' | 'filled' | undefined;
            let varyColors: boolean | undefined;
            const ser: ChartRadarSeries[] = [];
            let dLbls: ChartDataLabels | undefined;
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'radarStyle':
                        seq.single(1, child.name);
                        radarStyle = readChartEnum(
                            child,
                            RADAR_STYLES,
                            '<c:radarStyle>',
                            partPath,
                            'standard',
                        );
                        return;
                    case 'varyColors':
                        seq.single(2, child.name);
                        varyColors = readChartBoolean(child, '<c:varyColors>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(3, child.name);
                        ser.push(readRadarSeries(r, ctx));
                        return;
                    case 'dLbls':
                        seq.single(4, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'axId':
                        seq.repeatable(5, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(6, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (radarStyle === undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `<c:radarChart> requires <c:radarStyle> in ${partPath}`,
                    { path: partPath },
                );
            }
            assertAxIdCount(chartType, axIds, 2, 2, partPath);
            return { type: 'radarChart', radarStyle, varyColors, ser, dLbls, axIds };
        }

        case 'bubbleChart': {
            let varyColors: boolean | undefined;
            const ser: ChartBubbleSeries[] = [];
            let dLbls: ChartDataLabels | undefined;
            let bubble3D: boolean | undefined;
            let bubbleScale: number | undefined;
            let showNegBubbles: boolean | undefined;
            let sizeRepresents: 'area' | 'w' | undefined;
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'varyColors':
                        seq.single(1, child.name);
                        varyColors = readChartBoolean(child, '<c:varyColors>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(2, child.name);
                        ser.push(readBubbleSeries(r, ctx));
                        return;
                    case 'dLbls':
                        seq.single(3, child.name);
                        dLbls = readChartDataLabels(r, ctx);
                        return;
                    case 'bubble3D':
                        seq.single(4, child.name);
                        bubble3D = readChartBoolean(child, '<c:bubble3D>', partPath);
                        return;
                    case 'bubbleScale':
                        seq.single(5, child.name);
                        bubbleScale = readChartPercent(
                            child,
                            isStrict,
                            '<c:bubbleScale>',
                            partPath,
                            0,
                            300,
                            100,
                        );
                        return;
                    case 'showNegBubbles':
                        seq.single(6, child.name);
                        showNegBubbles = readChartBoolean(child, '<c:showNegBubbles>', partPath);
                        return;
                    case 'sizeRepresents':
                        seq.single(7, child.name);
                        sizeRepresents = readChartEnum(
                            child,
                            SIZE_REPRESENTS,
                            '<c:sizeRepresents>',
                            partPath,
                            'area',
                        );
                        return;
                    case 'axId':
                        seq.repeatable(8, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(9, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            assertAxIdCount(chartType, axIds, 2, 2, partPath);
            return {
                type: 'bubbleChart',
                varyColors,
                ser,
                dLbls,
                bubble3D,
                bubbleScale,
                showNegBubbles,
                sizeRepresents,
                axIds,
            };
        }

        case 'surfaceChart':
        case 'surface3DChart': {
            let wireframe: boolean | undefined;
            const ser: ChartSurfaceSeries[] = [];
            let bandFmts: ChartBandFormat[] | undefined;
            const axIds: number[] = [];

            r.readChildren((child) => {
                if (child.namespace !== cNs) {
                    return;
                }
                switch (child.name) {
                    case 'wireframe':
                        seq.single(1, child.name);
                        wireframe = readChartBoolean(child, '<c:wireframe>', partPath);
                        return;
                    case 'ser':
                        seq.repeatable(2, child.name);
                        ser.push(readSurfaceSeries(r, ctx));
                        return;
                    case 'bandFmts':
                        seq.single(3, child.name);
                        bandFmts = readBandFormats(r, cNs, dmlNs, partPath);
                        return;
                    case 'axId':
                        seq.repeatable(4, child.name);
                        axIds.push(readChartAxisId(child, '<c:axId>', partPath));
                        return;
                    case 'extLst':
                        seq.single(5, child.name);
                        return;
                    default:
                        seq.unexpected(child.name);
                }
            });

            if (chartType === 'surfaceChart') {
                assertAxIdCount(chartType, axIds, 2, 3, partPath);
                return { type: 'surfaceChart', wireframe, ser, bandFmts, axIds };
            }
            assertAxIdCount(chartType, axIds, 3, 3, partPath);
            return { type: 'surface3DChart', wireframe, ser, bandFmts, axIds };
        }
    }
}
