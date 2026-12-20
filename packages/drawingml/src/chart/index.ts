import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlNode, XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    createDrawingMlPartBase,
} from '../common/namespace.js';
import type { DrawingMlPartModel } from '../common/namespace.js';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import { readDrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import { readDrawingTextBody } from '../main/text-body.js';
import type { DrawingTextBody } from '../main/text-body.js';
import { readColorMapping } from '../main/theme.js';
import type { ColorMapping } from '../main/theme.js';
import { readChartAxis } from './axes.js';
import type { ChartAxis } from './axes.js';
import { ChartParseContext } from './context.js';
import { readChartDataLabel, readChartMarker, readChartTitle } from './data.js';
import type { ChartDataLabel, ChartMarker, ChartTitle } from './data.js';
import { readChartExtLst } from './extensions.js';
import type { ChartExtension } from './extensions.js';
import { CHART_PLOT_TYPES, readChartPlot } from './series.js';
import type { ChartPlot } from './series.js';
import { readStyleAlternatives } from './style-alternatives.js';
import type { ChartStyleAlternatives } from './style-alternatives.js';
import { readChartSurface } from './surface.js';
import type { ChartSurface } from './surface.js';
import {
    parseChartDoubleValue,
    readChartBoolean,
    readChartEnum,
    readChartLayout,
    readChartPercent,
    readChartRelId,
    readChartSignedInt,
    readChartUnsignedInt,
} from './values.js';
import type { ChartLayout } from './values.js';

/**
 * 图例单条目覆写（`<c:legendEntry>`，`CT_LegendEntry`，ECMA-376 Part 1 §21.2.2.92）。
 * @public
 */
export interface ChartLegendEntry {
    readonly idx: number;
    readonly delete: boolean | undefined;
    readonly txPr: DrawingTextBody | undefined;
}

/**
 * 图表图例（`<c:legend>`，`CT_Legend`，ECMA-376 Part 1 §21.2.2.91）。
 * @public
 */
export interface ChartLegend {
    readonly legendPos: 'b' | 'tr' | 'l' | 'r' | 't' | undefined;
    readonly legendEntries: readonly ChartLegendEntry[];
    readonly layout: ChartLayout | undefined;
    readonly overlay: boolean | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
}

/**
 * 图表数据表（`<c:dTable>`，`CT_DTable`，ECMA-376 Part 1 §21.2.2.54）。
 * @public
 */
export interface ChartDataTable {
    readonly showHorzBorder: boolean | undefined;
    readonly showVertBorder: boolean | undefined;
    readonly showOutline: boolean | undefined;
    readonly showKeys: boolean | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
}

/**
 * 三维视图设置（`<c:view3D>`，`CT_View3D`，ECMA-376 Part 1 §21.2.2.226）。
 * @public
 */
export interface ChartView3D {
    readonly rotX: number | undefined;
    readonly hPercent: number | undefined;
    readonly rotY: number | undefined;
    readonly depthPercent: number | undefined;
    readonly rAngAx: boolean | undefined;
    readonly perspective: number | undefined;
}

/**
 * 绘图区（`<c:plotArea>`，`CT_PlotArea`，ECMA-376 Part 1 §21.2.2.145）。
 * @public
 */
export interface ChartPlotArea {
    readonly layout: ChartLayout | undefined;
    readonly charts: readonly ChartPlot[];
    readonly axes: readonly ChartAxis[];
    readonly dTable: ChartDataTable | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
}

/**
 * 图表主体（`<c:chart>`，`CT_Chart`，ECMA-376 Part 1 §21.2.2.27）。
 * @public
 */
export interface Chart {
    readonly title: ChartTitle | undefined;
    readonly autoTitleDeleted: boolean | undefined;
    /** 按 XML 顺序保留透视图格式。省略容器为 undefined，显式空容器为 []。 */
    readonly pivotFmts: readonly ChartPivotFormat[] | undefined;
    readonly view3D: ChartView3D | undefined;
    readonly floor: ChartSurface | undefined;
    readonly sideWall: ChartSurface | undefined;
    readonly backWall: ChartSurface | undefined;
    readonly plotArea: ChartPlotArea;
    readonly legend: ChartLegend | undefined;
    readonly plotVisOnly: boolean | undefined;
    readonly dispBlanksAs: 'span' | 'gap' | 'zero' | undefined;
    readonly showDLblsOverMax: boolean | undefined;
    readonly extLst: readonly ChartExtension[];
}

/**
 * 透视图格式（`<c:pivotFmt>`，ECMA-376 Part 1 §21.2.2.142）。
 * idx 与嵌套数据标签的 idx 各自保留。
 * @public
 */
export interface ChartPivotFormat {
    readonly idx: number;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly marker: ChartMarker | undefined;
    readonly dLbl: ChartDataLabel | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 数据透视图源引用（`<c:pivotSource>`，`CT_PivotSource`，ECMA-376 Part 1 §21.2.2.144）。
 * @public
 */
export interface ChartPivotSource {
    readonly name: string;
    readonly fmtId: number;
}

/**
 * 图表根的扩展，独立于 c:chart 的扩展。透视源保留子元素的命名空间。
 * @public
 */
export type ChartSpaceExtension =
    | DrawingExtension
    | {
          readonly type: 'pivot';
          readonly uri: string;
          readonly children: readonly (
              | ({
                    readonly type: 'pivotSource';
                    readonly childNamespace: string;
                    /** 按出现顺序保留各组扩展。 */
                    readonly extensionLists: readonly (readonly DrawingExtension[])[];
                } & ChartPivotSource)
              | { readonly type: 'unknown'; readonly node: XmlNode }
          )[];
      };

/**
 * 图表保护设置（`<c:protection>`，`CT_Protection`，ECMA-376 Part 1 §21.2.2.149）。
 * @public
 */
export interface ChartProtection {
    readonly chartObject: boolean | undefined;
    readonly data: boolean | undefined;
    readonly formatting: boolean | undefined;
    readonly selection: boolean | undefined;
    readonly userInterface: boolean | undefined;
}

/**
 * 图表外部数据引用（`<c:externalData>`，`CT_ExternalData`，ECMA-376 Part 1 §21.2.2.63）。
 * @public
 */
export interface ChartExternalData {
    readonly rId: string;
    readonly autoUpdate: boolean | undefined;
}

/**
 * 图表页眉页脚（`<c:headerFooter>`，`CT_HeaderFooter`，ECMA-376 Part 1 §21.2.2.79）。
 * @public
 */
export interface ChartHeaderFooter {
    readonly alignWithMargins: boolean | undefined;
    readonly differentOddEven: boolean | undefined;
    readonly differentFirst: boolean | undefined;
    readonly oddHeader: string | undefined;
    readonly oddFooter: string | undefined;
    readonly evenHeader: string | undefined;
    readonly evenFooter: string | undefined;
    readonly firstHeader: string | undefined;
    readonly firstFooter: string | undefined;
}

/**
 * 图表页边距（`<c:pageMargins>`，`CT_PageMargins`，ECMA-376 Part 1 §21.2.2.132）。
 * @public
 */
export interface ChartPageMargins {
    readonly l: number;
    readonly r: number;
    readonly t: number;
    readonly b: number;
    readonly header: number;
    readonly footer: number;
}

/**
 * 图表页面设置（`<c:pageSetup>`，`CT_PageSetup`，ECMA-376 Part 1 §21.2.2.133）。
 * @public
 */
export interface ChartPageSetup {
    readonly paperSize: number | undefined;
    readonly paperHeight: string | undefined;
    readonly paperWidth: string | undefined;
    readonly firstPageNumber: number | undefined;
    readonly orientation: 'default' | 'portrait' | 'landscape' | undefined;
    readonly blackAndWhite: boolean | undefined;
    readonly draft: boolean | undefined;
    readonly useFirstPageNumber: boolean | undefined;
    readonly horizontalDpi: number | undefined;
    readonly verticalDpi: number | undefined;
    readonly copies: number | undefined;
}

/**
 * 图表打印设置（`<c:printSettings>`，`CT_PrintSettings`，ECMA-376 Part 1 §21.2.2.148）。
 * @public
 */
export interface ChartPrintSettings {
    readonly headerFooter: ChartHeaderFooter | undefined;
    readonly pageMargins: ChartPageMargins | undefined;
    readonly pageSetup: ChartPageSetup | undefined;
    readonly legacyDrawingHFRId: string | undefined;
}

/**
 * DrawingML Chart Part 忠实只读模型（`xl/charts/chart*.xml`，`c:chartSpace`）。
 * @public
 */
export interface ChartPart extends DrawingMlPartModel {
    readonly date1904: boolean | undefined;
    readonly lang: string | undefined;
    readonly roundedCorners: boolean | undefined;
    /** 仅对应 chartSpace 的直接子元素 c:style。 */
    readonly style: number | undefined;
    readonly styleAlternatives: ChartStyleAlternatives | undefined;
    readonly clrMapOvr: ColorMapping | undefined;
    readonly pivotSource: ChartPivotSource | undefined;
    readonly protection: ChartProtection | undefined;
    readonly chart: Chart;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly externalData: ChartExternalData | undefined;
    readonly printSettings: ChartPrintSettings | undefined;
    readonly userShapesRId: string | undefined;
    readonly extLst: readonly ChartSpaceExtension[];
}

const AXIS_TYPES = new Set<string>(['catAx', 'valAx', 'dateAx', 'serAx']);
const LEGEND_POS = new Set<string>(['b', 'tr', 'l', 'r', 't']);
const DISP_BLANKS = new Set<string>(['span', 'gap', 'zero']);
const PAGE_ORIENTATIONS = new Set<string>(['default', 'portrait', 'landscape']);
const POSITIVE_UNIVERSAL_MEASURE_PATTERN = /^[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)$/;

/**
 * 流式解析 DrawingML Chart Part（`c:chartSpace`，兼容 Transitional 与 Strict）。
 * @public
 */
export function parseChartPart(part: Part): ChartPart {
    const partPath = part.path;
    let date1904: boolean | undefined;
    let lang: string | undefined;
    let roundedCorners: boolean | undefined;
    let style: number | undefined;
    let styleAlternatives: ChartStyleAlternatives | undefined;
    let clrMapOvr: ColorMapping | undefined;
    let pivotSource: ChartPivotSource | undefined;
    let protection: ChartProtection | undefined;
    let chart: Chart | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let externalData: ChartExternalData | undefined;
    let printSettings: ChartPrintSettings | undefined;
    let userShapesRId: string | undefined;
    let extLst: readonly ChartSpaceExtension[] = [];
    let ctx: ChartParseContext | undefined;

    const bytes = part.bytes();
    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (
            root.name !== 'chartSpace' ||
            (root.namespace !== DRAWINGML_CHART_NS && root.namespace !== DRAWINGML_CHART_STRICT_NS)
        ) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Expected <c:chartSpace> root element in ${partPath}, got <${root.name}> (ns=${JSON.stringify(root.namespace)})`,
                { path: partPath },
            );
        }

        const cNs = root.namespace;
        const isStrict = cNs === DRAWINGML_CHART_STRICT_NS;
        const dmlNs = isStrict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        const chartCtx = new ChartParseContext(cNs, dmlNs, isStrict, partPath);
        ctx = chartCtx;
        let stage = 0;

        r.readChildren((child) => {
            const advance = (next: number, name = `c:${child.name}`) => {
                if (stage >= next) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <${name}> in <c:chartSpace> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = next;
            };
            if (child.namespace !== cNs) {
                const alternatives = readStyleAlternatives(r, child, cNs, partPath);
                if (alternatives) {
                    advance(4, 'mc:AlternateContent');
                    styleAlternatives = alternatives;
                }
                return;
            }
            switch (child.name) {
                case 'date1904':
                    advance(1);
                    date1904 = readChartBoolean(child, '<c:date1904>', partPath);
                    return;
                case 'lang': {
                    advance(2);
                    const rawLang = child.attr('val');
                    if (rawLang === undefined) {
                        throw new DrawingMlError(
                            'INVALID_CHART',
                            `Missing required val attribute on <c:lang> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    lang = trimXmlWs(rawLang);
                    return;
                }
                case 'roundedCorners':
                    advance(3);
                    roundedCorners = readChartBoolean(child, '<c:roundedCorners>', partPath);
                    return;
                case 'style':
                    advance(4);
                    style = readChartUnsignedInt(child, '<c:style>', partPath, 1, 48);
                    return;
                case 'clrMapOvr':
                    advance(5);
                    clrMapOvr = readColorMapping(child, 'INVALID_CHART', '<c:clrMapOvr>', partPath);
                    return;
                case 'pivotSource':
                    advance(6);
                    pivotSource = readPivotSource(r, cNs, partPath);
                    return;
                case 'protection':
                    advance(7);
                    protection = readProtection(r, cNs, partPath);
                    return;
                case 'chart':
                    advance(8);
                    chart = readChart(r, chartCtx);
                    return;
                case 'spPr':
                    advance(9);
                    spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                    return;
                case 'txPr':
                    advance(10);
                    txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                    return;
                case 'externalData':
                    advance(11);
                    externalData = readExternalData(r, child, cNs, isStrict, partPath);
                    return;
                case 'printSettings':
                    advance(12);
                    printSettings = readPrintSettings(r, cNs, isStrict, partPath);
                    return;
                case 'userShapes':
                    advance(13);
                    userShapesRId = readChartRelId(child, isStrict, '<c:userShapes>', partPath);
                    return;
                case 'extLst':
                    advance(14);
                    extLst = readChartSpaceExtensions(r, cNs, partPath);
                    return;
            }
        });
    });

    if (chart === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:chartSpace> requires a <c:chart> element in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        ...createDrawingMlPartBase(part, bytes, ctx?.diagnostics()),
        date1904,
        lang,
        roundedCorners,
        style,
        styleAlternatives,
        clrMapOvr,
        pivotSource,
        protection,
        chart,
        spPr,
        txPr,
        externalData,
        printSettings,
        userShapesRId,
        extLst,
    };
}

function readChart(r: XmlReader, ctx: ChartParseContext): Chart {
    const { cNs, dmlNs, isStrict, path: partPath } = ctx;
    let title: ChartTitle | undefined;
    let autoTitleDeleted: boolean | undefined;
    let pivotFmts: readonly ChartPivotFormat[] | undefined;
    let view3D: ChartView3D | undefined;
    let floor: ChartSurface | undefined;
    let sideWall: ChartSurface | undefined;
    let backWall: ChartSurface | undefined;
    let plotArea: ChartPlotArea | undefined;
    let legend: ChartLegend | undefined;
    let plotVisOnly: boolean | undefined;
    let dispBlanksAs: 'span' | 'gap' | 'zero' | undefined;
    let showDLblsOverMax: boolean | undefined;
    let extLst: readonly ChartExtension[] = [];
    let hasExtLst = false;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:chart> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'title':
                advance(1);
                title = readChartTitle(r, cNs, dmlNs, partPath);
                return;
            case 'autoTitleDeleted':
                advance(2);
                autoTitleDeleted = readChartBoolean(child, '<c:autoTitleDeleted>', partPath);
                return;
            case 'pivotFmts':
                advance(3);
                pivotFmts = readPivotFormats(r, ctx);
                return;
            case 'view3D':
                advance(4);
                view3D = readView3D(r, cNs, isStrict, partPath);
                return;
            case 'floor':
                advance(5);
                floor = readChartSurface(r, cNs, dmlNs, isStrict, partPath, child.name);
                return;
            case 'sideWall':
                advance(6);
                sideWall = readChartSurface(r, cNs, dmlNs, isStrict, partPath, child.name);
                return;
            case 'backWall':
                advance(7);
                backWall = readChartSurface(r, cNs, dmlNs, isStrict, partPath, child.name);
                return;
            case 'plotArea':
                advance(8);
                plotArea = readPlotArea(r, ctx);
                return;
            case 'legend':
                advance(9);
                legend = readLegend(r, cNs, dmlNs, partPath);
                return;
            case 'plotVisOnly':
                advance(10);
                plotVisOnly = readChartBoolean(child, '<c:plotVisOnly>', partPath);
                return;
            case 'dispBlanksAs':
                advance(11);
                dispBlanksAs = readChartEnum(
                    child,
                    DISP_BLANKS,
                    '<c:dispBlanksAs>',
                    partPath,
                    'zero',
                );
                return;
            case 'showDLblsOverMax':
                if (showDLblsOverMax !== undefined) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:showDLblsOverMax> in <c:chart> in ${partPath}`,
                        { path: partPath },
                    );
                }
                // Excel 16 原生写出含 c16r3:dataDisplayOptions16 时常将 <c:extLst> 置于 <c:showDLblsOverMax> 之前。
                stage = Math.max(stage, 12);
                showDLblsOverMax = readChartBoolean(child, '<c:showDLblsOverMax>', partPath);
                return;
            case 'extLst':
                if (hasExtLst) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:extLst> in <c:chart> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = Math.max(stage, 12);
                hasExtLst = true;
                extLst = readChartExtLst(r, cNs, partPath);
                return;
        }
    });

    if (plotArea === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:chart> requires a <c:plotArea> element in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        title,
        autoTitleDeleted,
        pivotFmts,
        view3D,
        floor,
        sideWall,
        backWall,
        plotArea,
        legend,
        plotVisOnly,
        dispBlanksAs,
        showDLblsOverMax,
        extLst,
    };
}

function readPivotFormats(r: XmlReader, ctx: ChartParseContext): readonly ChartPivotFormat[] {
    const { cNs, path: partPath } = ctx;
    const formats: ChartPivotFormat[] = [];
    r.readChildren((child) => {
        if (child.namespace !== cNs) return;
        if (child.name !== 'pivotFmt') {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected <c:${child.name}> in <c:pivotFmts> in ${partPath}`,
                { path: partPath },
            );
        }
        formats.push(readPivotFormat(r, ctx));
    });
    return formats;
}

const PIVOT_FORMAT_ORDER = ['idx', 'spPr', 'txPr', 'marker', 'dLbl', 'extLst'];

function readPivotFormat(r: XmlReader, ctx: ChartParseContext): ChartPivotFormat {
    const { cNs, dmlNs, path: partPath } = ctx;
    let idx: number | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let marker: ChartMarker | undefined;
    let dLbl: ChartDataLabel | undefined;
    let extLst: readonly DrawingExtension[] = [];
    let last = -1;
    r.readChildren((child) => {
        if (child.namespace !== cNs) return;
        const next = PIVOT_FORMAT_ORDER.indexOf(child.name);
        if (next <= last) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected or out-of-order <c:${child.name}> in <c:pivotFmt> in ${partPath}`,
                { path: partPath },
            );
        }
        last = next;
        switch (child.name) {
            case 'idx':
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                r.readChildren((nested) => {
                    if (nested.namespace === cNs) {
                        throw new DrawingMlError(
                            'INVALID_CHART',
                            `Unexpected <c:${nested.name}> in <c:idx> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                });
                return;
            case 'spPr':
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'marker':
                marker = readChartMarker(r, cNs, dmlNs, partPath);
                return;
            case 'dLbl':
                dLbl = readChartDataLabel(r, ctx);
                return;
            case 'extLst':
                extLst = readDrawingExtLst(r, cNs, false, 'INVALID_CHART', partPath);
                return;
        }
    });
    if (idx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:pivotFmt> requires an <c:idx> element in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, spPr, txPr, marker, dLbl, extLst };
}

function readPlotArea(r: XmlReader, ctx: ChartParseContext): ChartPlotArea {
    const { cNs, dmlNs, isStrict, path: partPath } = ctx;
    let layout: ChartLayout | undefined;
    const charts: ChartPlot[] = [];
    const axes: ChartAxis[] = [];
    let dTable: ChartDataTable | undefined;
    let spPr: DrawingShapeProperties | undefined;
    // 1=layout, 2=charts(1..*), 3=axes(0..*), 4=dTable, 5=spPr, 6=extLst
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (child.name === 'layout') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:layout> in <c:plotArea> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            layout = readChartLayout(r, cNs, partPath);
            return;
        }
        if (CHART_PLOT_TYPES.has(child.name)) {
            if (stage >= 3) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Out-of-order chart element <c:${child.name}> in <c:plotArea> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            charts.push(readChartPlot(r, child.name as ChartPlot['type'], ctx));
            return;
        }
        if (AXIS_TYPES.has(child.name)) {
            if (stage >= 4) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Out-of-order axis element <c:${child.name}> in <c:plotArea> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 3;
            axes.push(
                readChartAxis(r, child.name as ChartAxis['type'], cNs, dmlNs, isStrict, partPath),
            );
            return;
        }
        if (child.name === 'dTable') {
            if (stage >= 4) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:dTable> in <c:plotArea> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 4;
            dTable = readDataTable(r, cNs, dmlNs, partPath);
            return;
        }
        if (child.name === 'spPr') {
            if (stage >= 5) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:spPr> in <c:plotArea> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 5;
            spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 6) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:extLst> in <c:plotArea> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 6;
        }
    });

    if (charts.length === 0) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:plotArea> requires at least one chart element in ${partPath}`,
            { path: partPath },
        );
    }

    return { layout, charts, axes, dTable, spPr };
}

function readLegend(r: XmlReader, cNs: string, dmlNs: string, partPath: string): ChartLegend {
    let legendPos: 'b' | 'tr' | 'l' | 'r' | 't' | undefined;
    const legendEntries: ChartLegendEntry[] = [];
    let layout: ChartLayout | undefined;
    let overlay: boolean | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:legend> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'legendPos':
                advance(1);
                legendPos = readChartEnum(child, LEGEND_POS, '<c:legendPos>', partPath, 'r');
                return;
            case 'legendEntry':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Out-of-order <c:legendEntry> in <c:legend> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                legendEntries.push(readLegendEntry(r, cNs, dmlNs, partPath));
                return;
            case 'layout':
                advance(3);
                layout = readChartLayout(r, cNs, partPath);
                return;
            case 'overlay':
                advance(4);
                overlay = readChartBoolean(child, '<c:overlay>', partPath);
                return;
            case 'spPr':
                advance(5);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                advance(6);
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'extLst':
                advance(7);
                return;
        }
    });

    return { legendPos, legendEntries, layout, overlay, spPr, txPr };
}

function readLegendEntry(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartLegendEntry {
    let idx: number | undefined;
    let deleted: boolean | undefined;
    let txPr: DrawingTextBody | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (child.name === 'idx') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:idx> in <c:legendEntry> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            idx = readChartUnsignedInt(child, '<c:idx>', partPath);
            return;
        }
        if (child.name === 'delete') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Conflicting or duplicate <c:delete> in <c:legendEntry> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            deleted = readChartBoolean(child, '<c:delete>', partPath);
            return;
        }
        if (child.name === 'txPr') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Conflicting or duplicate <c:txPr> in <c:legendEntry> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 3) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:extLst> in <c:legendEntry> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 3;
        }
    });

    if (idx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:legendEntry> requires an <c:idx> element in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, delete: deleted, txPr };
}

function readDataTable(r: XmlReader, cNs: string, dmlNs: string, partPath: string): ChartDataTable {
    let showHorzBorder: boolean | undefined;
    let showVertBorder: boolean | undefined;
    let showOutline: boolean | undefined;
    let showKeys: boolean | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:dTable> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'showHorzBorder':
                advance(1);
                showHorzBorder = readChartBoolean(child, '<c:showHorzBorder>', partPath);
                return;
            case 'showVertBorder':
                advance(2);
                showVertBorder = readChartBoolean(child, '<c:showVertBorder>', partPath);
                return;
            case 'showOutline':
                advance(3);
                showOutline = readChartBoolean(child, '<c:showOutline>', partPath);
                return;
            case 'showKeys':
                advance(4);
                showKeys = readChartBoolean(child, '<c:showKeys>', partPath);
                return;
            case 'spPr':
                advance(5);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                advance(6);
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'extLst':
                advance(7);
                return;
        }
    });

    return { showHorzBorder, showVertBorder, showOutline, showKeys, spPr, txPr };
}

function readView3D(r: XmlReader, cNs: string, isStrict: boolean, partPath: string): ChartView3D {
    let rotX: number | undefined;
    let hPercent: number | undefined;
    let rotY: number | undefined;
    let depthPercent: number | undefined;
    let rAngAx: boolean | undefined;
    let perspective: number | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:view3D> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'rotX':
                advance(1);
                rotX = readChartSignedInt(child, '<c:rotX>', partPath, -90, 90, 0);
                return;
            case 'hPercent':
                advance(2);
                hPercent = readChartPercent(child, isStrict, '<c:hPercent>', partPath, 5, 500, 100);
                return;
            case 'rotY':
                advance(3);
                rotY = readChartUnsignedInt(child, '<c:rotY>', partPath, 0, 360, 0);
                return;
            case 'depthPercent':
                advance(4);
                depthPercent = readChartPercent(
                    child,
                    isStrict,
                    '<c:depthPercent>',
                    partPath,
                    20,
                    2000,
                    100,
                );
                return;
            case 'rAngAx':
                advance(5);
                rAngAx = readChartBoolean(child, '<c:rAngAx>', partPath);
                return;
            case 'perspective':
                advance(6);
                perspective = readChartUnsignedInt(child, '<c:perspective>', partPath, 0, 240, 30);
                return;
            case 'extLst':
                advance(7);
                return;
        }
    });

    return { rotX, hPercent, rotY, depthPercent, rAngAx, perspective };
}

const PIVOT_SOURCE_URI = '{723BEF56-08C2-4564-9609-F4CBC75E7E54}';
const C15_NS = 'http://schemas.microsoft.com/office/drawing/2012/chart';

function readChartSpaceExtensions(
    r: XmlReader,
    cNs: string,
    path: string,
): readonly ChartSpaceExtension[] {
    type Pivot = Extract<ChartSpaceExtension, { type: 'pivot' }>;
    return readDrawingExtLst<Pivot>(r, cNs, false, 'INVALID_CHART', path, (uri) => {
        if (uri.toUpperCase() !== PIVOT_SOURCE_URI) return undefined;
        const children: Pivot['children'][number][] = [];
        r.readChildren((child) => {
            if (child.namespace === C15_NS && child.name === 'pivotSource')
                children.push({ type: 'pivotSource', ...readPivotFields(r, path, 'extension') });
            else children.push({ type: 'unknown', node: r.readNode() });
        });
        return { type: 'pivot', uri, children };
    });
}

function readPivotSource(r: XmlReader, cNs: string, partPath: string): ChartPivotSource {
    const { name, fmtId } = readPivotFields(r, partPath, cNs);
    return { name, fmtId };
}

function readPivotFields(r: XmlReader, partPath: string, sourceNs: string) {
    const extensionLists: (readonly DrawingExtension[])[] = [];
    let childNamespace = sourceNs === 'extension' ? undefined : sourceNs;
    let name: string | undefined;
    let fmtId: number | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (sourceNs === 'extension') {
            if (child.namespace !== DRAWINGML_CHART_NS && child.namespace !== C15_NS) return;
            childNamespace ??= child.namespace;
            if (childNamespace !== child.namespace)
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Mixed pivotSource namespaces in ${partPath}`,
                    { path: partPath },
                );
        } else if (child.namespace !== sourceNs) return;
        switch (child.name) {
            case 'name':
                if (stage >= 1) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:name> in <c:pivotSource> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                name = r.readText();
                return;
            case 'fmtId':
                if (stage >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:fmtId> in <c:pivotSource> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                fmtId = readChartUnsignedInt(child, '<c:fmtId>', partPath);
                return;
            case 'extLst':
                stage = 3;
                if (sourceNs === 'extension')
                    extensionLists.push(
                        readDrawingExtLst(r, child.namespace, false, 'INVALID_CHART', partPath),
                    );
                return;
            default:
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Unexpected element <c:${child.name}> in <c:pivotSource> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    if (name === undefined || fmtId === undefined || childNamespace === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:pivotSource> requires <c:name> and <c:fmtId> in ${partPath}`,
            { path: partPath },
        );
    }
    return { name, fmtId, childNamespace, extensionLists };
}

function readProtection(r: XmlReader, cNs: string, partPath: string): ChartProtection {
    let chartObject: boolean | undefined;
    let data: boolean | undefined;
    let formatting: boolean | undefined;
    let selection: boolean | undefined;
    let userInterface: boolean | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:protection> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'chartObject':
                advance(1);
                chartObject = readChartBoolean(child, '<c:chartObject>', partPath);
                return;
            case 'data':
                advance(2);
                data = readChartBoolean(child, '<c:data>', partPath);
                return;
            case 'formatting':
                advance(3);
                formatting = readChartBoolean(child, '<c:formatting>', partPath);
                return;
            case 'selection':
                advance(4);
                selection = readChartBoolean(child, '<c:selection>', partPath);
                return;
            case 'userInterface':
                advance(5);
                userInterface = readChartBoolean(child, '<c:userInterface>', partPath);
                return;
        }
    });

    return { chartObject, data, formatting, selection, userInterface };
}

function readExternalData(
    r: XmlReader,
    tag: XmlStartTag,
    cNs: string,
    isStrict: boolean,
    partPath: string,
): ChartExternalData {
    const rId = readChartRelId(tag, isStrict, '<c:externalData>', partPath);
    let autoUpdate: boolean | undefined;
    r.readChildren((child) => {
        if (child.namespace === cNs && child.name === 'autoUpdate') {
            if (autoUpdate !== undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:autoUpdate> in <c:externalData> in ${partPath}`,
                    { path: partPath },
                );
            }
            autoUpdate = readChartBoolean(child, '<c:autoUpdate>', partPath);
        }
    });
    return { rId, autoUpdate };
}

function readPrintSettings(
    r: XmlReader,
    cNs: string,
    isStrict: boolean,
    partPath: string,
): ChartPrintSettings {
    let headerFooter: ChartHeaderFooter | undefined;
    let pageMargins: ChartPageMargins | undefined;
    let pageSetup: ChartPageSetup | undefined;
    let legacyDrawingHFRId: string | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:printSettings> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'headerFooter':
                advance(1);
                headerFooter = readHeaderFooter(r, child, cNs, partPath);
                return;
            case 'pageMargins':
                advance(2);
                pageMargins = readPageMargins(child, partPath);
                return;
            case 'pageSetup':
                advance(3);
                pageSetup = readPageSetup(child, partPath);
                return;
            case 'legacyDrawingHF':
                if (isStrict) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `<c:legacyDrawingHF> is not permitted in Strict ChartML in ${partPath}`,
                        { path: partPath },
                    );
                }
                advance(4);
                legacyDrawingHFRId = readChartRelId(
                    child,
                    isStrict,
                    '<c:legacyDrawingHF>',
                    partPath,
                );
                return;
        }
    });

    return { headerFooter, pageMargins, pageSetup, legacyDrawingHFRId };
}

function readHeaderFooter(
    r: XmlReader,
    tag: XmlStartTag,
    cNs: string,
    partPath: string,
): ChartHeaderFooter {
    const rawAlign = tag.attr('alignWithMargins');
    const rawOddEven = tag.attr('differentOddEven');
    const rawFirst = tag.attr('differentFirst');
    const alignWithMargins =
        rawAlign !== undefined
            ? parseXmlBoolean(
                  rawAlign,
                  '<c:headerFooter alignWithMargins>',
                  'INVALID_CHART',
                  partPath,
              )
            : undefined;
    const differentOddEven =
        rawOddEven !== undefined
            ? parseXmlBoolean(
                  rawOddEven,
                  '<c:headerFooter differentOddEven>',
                  'INVALID_CHART',
                  partPath,
              )
            : undefined;
    const differentFirst =
        rawFirst !== undefined
            ? parseXmlBoolean(
                  rawFirst,
                  '<c:headerFooter differentFirst>',
                  'INVALID_CHART',
                  partPath,
              )
            : undefined;

    let oddHeader: string | undefined;
    let oddFooter: string | undefined;
    let evenHeader: string | undefined;
    let evenFooter: string | undefined;
    let firstHeader: string | undefined;
    let firstFooter: string | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:headerFooter> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'oddHeader':
                advance(1);
                oddHeader = r.readText();
                return;
            case 'oddFooter':
                advance(2);
                oddFooter = r.readText();
                return;
            case 'evenHeader':
                advance(3);
                evenHeader = r.readText();
                return;
            case 'evenFooter':
                advance(4);
                evenFooter = r.readText();
                return;
            case 'firstHeader':
                advance(5);
                firstHeader = r.readText();
                return;
            case 'firstFooter':
                advance(6);
                firstFooter = r.readText();
                return;
        }
    });

    return {
        alignWithMargins,
        differentOddEven,
        differentFirst,
        oddHeader,
        oddFooter,
        evenHeader,
        evenFooter,
        firstHeader,
        firstFooter,
    };
}

function readPageMargins(tag: XmlStartTag, partPath: string): ChartPageMargins {
    const req = (name: string): number => {
        const raw = tag.attr(name);
        if (raw === undefined) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Missing required ${name} attribute on <c:pageMargins> in ${partPath}`,
                { path: partPath },
            );
        }
        return parseChartDoubleValue(raw, `<c:pageMargins ${name}>`, partPath);
    };
    return {
        l: req('l'),
        r: req('r'),
        t: req('t'),
        b: req('b'),
        header: req('header'),
        footer: req('footer'),
    };
}

function parseOptionalPositiveMeasure(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): string | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const trimmed = trimXmlWs(raw);
    if (!POSITIVE_UNIVERSAL_MEASURE_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Invalid ST_PositiveUniversalMeasure ${JSON.stringify(raw)} on <c:pageSetup ${attrName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed;
}

function readPageSetup(tag: XmlStartTag, partPath: string): ChartPageSetup {
    const optUint = (name: string): number | undefined => {
        const raw = tag.attr(name);
        return raw !== undefined
            ? parseUnsignedInt(raw, `<c:pageSetup ${name}>`, 'INVALID_CHART', partPath)
            : undefined;
    };
    const optInt = (name: string): number | undefined => {
        const raw = tag.attr(name);
        return raw !== undefined
            ? parseSignedInt(raw, `<c:pageSetup ${name}>`, 'INVALID_CHART', partPath)
            : undefined;
    };
    const optBool = (name: string): boolean | undefined => {
        const raw = tag.attr(name);
        return raw !== undefined
            ? parseXmlBoolean(raw, `<c:pageSetup ${name}>`, 'INVALID_CHART', partPath)
            : undefined;
    };
    const rawOrient = tag.attr('orientation');
    let orientation: ChartPageSetup['orientation'];
    if (rawOrient !== undefined) {
        const t = trimXmlWs(rawOrient);
        if (!PAGE_ORIENTATIONS.has(t)) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Invalid orientation ${JSON.stringify(rawOrient)} on <c:pageSetup> in ${partPath}`,
                { path: partPath },
            );
        }
        orientation = t as ChartPageSetup['orientation'];
    }
    return {
        paperSize: optUint('paperSize'),
        paperHeight: parseOptionalPositiveMeasure(tag.attr('paperHeight'), 'paperHeight', partPath),
        paperWidth: parseOptionalPositiveMeasure(tag.attr('paperWidth'), 'paperWidth', partPath),
        firstPageNumber: optUint('firstPageNumber'),
        orientation,
        blackAndWhite: optBool('blackAndWhite'),
        draft: optBool('draft'),
        useFirstPageNumber: optBool('useFirstPageNumber'),
        horizontalDpi: optInt('horizontalDpi'),
        verticalDpi: optInt('verticalDpi'),
        copies: optUint('copies'),
    };
}
