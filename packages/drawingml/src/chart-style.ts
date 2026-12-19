import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseChartDoubleValue } from './chart/values.js';
import { PartParseContext } from './common/diagnostics.js';
import { readDrawingExtLst } from './common/ext-lst.js';
import type { DrawingExtension } from './common/ext-lst.js';
import { CHART_STYLE_NS, DRAWINGML_MAIN_NS, createDrawingMlPartBase } from './common/namespace.js';
import type { DrawingMlPartModel } from './common/namespace.js';
import { parseUnsignedInt, trimXmlWs } from './common/values.js';
import { DrawingMlError } from './errors.js';
import { isDrawingColorTag, readColorTransforms, readDrawingColorElement } from './main/color.js';
import type { DrawingColor, DrawingColorTransform } from './main/color.js';
import { readDrawingShapeProperties } from './main/shape-props.js';
import type { DrawingShapeProperties } from './main/shape-props.js';
import { readBodyPr, readRunPr } from './main/text-body.js';
import type { DrawingTextBodyPr, DrawingTextRunPr } from './main/text-body.js';

/** 样式颜色引用，val 允许索引、auto 和任意字符串。 @public */
export interface ChartStyleColor {
    readonly val: string | undefined;
    readonly transforms: readonly DrawingColorTransform[];
}

/** 线条、填充和效果引用样式矩阵，字体引用字体集合。两种颜色声明可同时出现。 @public */
export interface ChartStyleReference<Index extends number | 'major' | 'minor' | 'none' = number> {
    readonly idx: Index;
    readonly mods: readonly string[] | undefined;
    readonly color: DrawingColor | undefined;
    readonly styleClr: ChartStyleColor | undefined;
}

/** 单个图表元素的样式声明。保留乱序的可选字段，误嵌的同级样式条目可经所属 Part 的 xmlDocument() 核对。 @public */
export interface ChartStyleEntry {
    readonly mods: readonly string[] | undefined;
    readonly lnRef: ChartStyleReference;
    /** 省略时为 undefined，显式空元素保留为空串。 */
    readonly lineWidthScale: number | '' | undefined;
    readonly fillRef: ChartStyleReference;
    readonly effectRef: ChartStyleReference;
    readonly fontRef: ChartStyleReference<'major' | 'minor' | 'none'>;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly defRPr: DrawingTextRunPr | undefined;
    readonly bodyPr: DrawingTextBodyPr | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 数据点标记布局（MS-ODRAWXML CT_MarkerLayout）。 @public */
export interface ChartStyleMarkerLayout {
    readonly symbol:
        | 'circle'
        | 'dash'
        | 'diamond'
        | 'dot'
        | 'plus'
        | 'square'
        | 'star'
        | 'triangle'
        | 'x'
        | undefined;
    /** 标记大小，单位为磅。 */
    readonly size: number | undefined;
}

/** 图表样式部件（MS-ODRAWXML §2.8.3.1）。 @public */
export interface ChartStylePart extends DrawingMlPartModel {
    readonly id: number | undefined;
    readonly axisTitle: ChartStyleEntry;
    readonly categoryAxis: ChartStyleEntry;
    readonly chartArea: ChartStyleEntry;
    readonly dataLabel: ChartStyleEntry;
    readonly dataLabelCallout: ChartStyleEntry | undefined;
    readonly dataPoint: ChartStyleEntry;
    readonly dataPoint3D: ChartStyleEntry;
    readonly dataPointLine: ChartStyleEntry;
    readonly dataPointMarker: ChartStyleEntry;
    readonly dataPointMarkerLayout: ChartStyleMarkerLayout | undefined;
    readonly dataPointWireframe: ChartStyleEntry;
    readonly dataTable: ChartStyleEntry;
    readonly downBar: ChartStyleEntry;
    readonly dropLine: ChartStyleEntry;
    readonly errorBar: ChartStyleEntry;
    readonly floor: ChartStyleEntry;
    readonly gridlineMajor: ChartStyleEntry;
    readonly gridlineMinor: ChartStyleEntry;
    readonly hiLoLine: ChartStyleEntry;
    readonly leaderLine: ChartStyleEntry;
    readonly legend: ChartStyleEntry;
    readonly plotArea: ChartStyleEntry;
    readonly plotArea3D: ChartStyleEntry;
    readonly seriesAxis: ChartStyleEntry;
    readonly seriesLine: ChartStyleEntry;
    readonly title: ChartStyleEntry;
    readonly trendline: ChartStyleEntry;
    readonly trendlineLabel: ChartStyleEntry;
    readonly upBar: ChartStyleEntry;
    readonly valueAxis: ChartStyleEntry;
    readonly wall: ChartStyleEntry;
    readonly extLst: readonly DrawingExtension[];
}

const markerSymbols = [
    'circle',
    'dash',
    'diamond',
    'dot',
    'plus',
    'square',
    'star',
    'triangle',
    'x',
] as const;

const styleOrder = [
    'axisTitle',
    'categoryAxis',
    'chartArea',
    'dataLabel',
    'dataLabelCallout',
    'dataPoint',
    'dataPoint3D',
    'dataPointLine',
    'dataPointMarker',
    'dataPointMarkerLayout',
    'dataPointWireframe',
    'dataTable',
    'downBar',
    'dropLine',
    'errorBar',
    'floor',
    'gridlineMajor',
    'gridlineMinor',
    'hiLoLine',
    'leaderLine',
    'legend',
    'plotArea',
    'plotArea3D',
    'seriesAxis',
    'seriesLine',
    'title',
    'trendline',
    'trendlineLabel',
    'upBar',
    'valueAxis',
    'wall',
    'extLst',
];
const optionalEntryFields = new Set(['lineWidthScale', 'spPr', 'defRPr', 'bodyPr', 'extLst']);
const entryOrder = [
    'lnRef',
    'lineWidthScale',
    'fillRef',
    'effectRef',
    'fontRef',
    'spPr',
    'defRPr',
    'bodyPr',
    'extLst',
];

function invalid(path: string, reason: string): never {
    throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
}

function readMods(tag: XmlStartTag) {
    const raw = tag.attr('mods');
    if (raw === undefined) return undefined;
    const list = trimXmlWs(raw);
    return list === '' ? [] : list.split(/[ \t\r\n]+/);
}

function readReference(r: XmlReader, tag: XmlStartTag, path: string) {
    const modifiers = readMods(tag);
    let color: DrawingColor | undefined;
    let styleClr: ChartStyleColor | undefined;
    r.readChildren((child) => {
        if (child.namespace !== CHART_STYLE_NS && child.namespace !== DRAWINGML_MAIN_NS) return;
        if (!styleClr && !color && isDrawingColorTag(child, DRAWINGML_MAIN_NS)) {
            color = readDrawingColorElement(r, child, DRAWINGML_MAIN_NS, 'INVALID_CHART', path);
        } else if (!styleClr && child.namespace === CHART_STYLE_NS && child.name === 'styleClr') {
            styleClr = {
                val: child.attr('val'),
                transforms: readColorTransforms(
                    r,
                    DRAWINGML_MAIN_NS,
                    false,
                    'INVALID_CHART',
                    path,
                    CHART_STYLE_NS,
                ),
            };
        } else invalid(path, `Unexpected <${child.name}> in <cs:${tag.name}>`);
    });
    return { mods: modifiers, color, styleClr };
}

function readExtensions(r: XmlReader, path: string) {
    return readDrawingExtLst(
        r,
        DRAWINGML_MAIN_NS,
        true,
        'INVALID_CHART',
        path,
        undefined,
        CHART_STYLE_NS,
    );
}

function readEntry(r: XmlReader, tag: XmlStartTag, ctx: PartParseContext): ChartStyleEntry {
    const { path } = ctx;
    const modifiers = readMods(tag);
    let lnRef: ChartStyleReference | undefined;
    let fillRef: ChartStyleReference | undefined;
    let effectRef: ChartStyleReference | undefined;
    let fontRef: ChartStyleEntry['fontRef'] | undefined;
    let lineWidthScale: ChartStyleEntry['lineWidthScale'];
    let spPr: DrawingShapeProperties | undefined;
    let defRPr: DrawingTextRunPr | undefined;
    let bodyPr: DrawingTextBodyPr | undefined;
    let extLst: readonly DrawingExtension[] = [];
    const seen = new Set<string>();
    let last = -1;
    r.readChildren((child) => {
        if (child.namespace === DRAWINGML_MAIN_NS)
            invalid(path, `Unexpected <a:${child.name}> in <cs:${tag.name}>`);
        if (child.namespace !== CHART_STYLE_NS) return;
        const index = entryOrder.indexOf(child.name);
        if (index < 0) {
            if (!styleOrder.includes(child.name))
                invalid(path, `Unexpected <cs:${child.name}> in <cs:${tag.name}>`);
            ctx.warn('UNEXPECTED_ELEMENT', `Unexpected <cs:${child.name}> in <cs:${tag.name}>`, {
                element: child.name,
            });
            r.skipElement();
            return;
        }
        if (seen.has(child.name)) invalid(path, `Duplicate <cs:${child.name}> in <cs:${tag.name}>`);
        seen.add(child.name);
        if (index < last) {
            if (!optionalEntryFields.has(child.name))
                invalid(path, `Out-of-order <cs:${child.name}> in <cs:${tag.name}>`);
            ctx.warn(
                'OUT_OF_ORDER_ELEMENT',
                `Out-of-order <cs:${child.name}> in <cs:${tag.name}>`,
                {
                    element: child.name,
                },
            );
        } else last = index;
        switch (child.name) {
            case 'lnRef':
            case 'fillRef':
            case 'effectRef': {
                const raw = child.attr('idx') ?? invalid(path, `Missing idx on <cs:${child.name}>`);
                const idx = parseUnsignedInt(raw, `<cs:${child.name} idx>`, 'INVALID_CHART', path);
                const ref = { idx, ...readReference(r, child, path) };
                if (child.name === 'lnRef') lnRef = ref;
                else if (child.name === 'fillRef') fillRef = ref;
                else effectRef = ref;
                break;
            }
            case 'fontRef': {
                const idx = trimXmlWs(child.attr('idx') ?? '');
                if (idx !== 'major' && idx !== 'minor' && idx !== 'none')
                    invalid(path, 'Invalid idx on <cs:fontRef>');
                fontRef = { idx, ...readReference(r, child, path) };
                break;
            }
            case 'lineWidthScale': {
                const text = r.readText();
                lineWidthScale =
                    text === '' ? '' : parseChartDoubleValue(text, '<cs:lineWidthScale>', path);
                break;
            }
            case 'spPr':
                spPr = readDrawingShapeProperties(
                    r,
                    child,
                    DRAWINGML_MAIN_NS,
                    'INVALID_CHART',
                    path,
                );
                break;
            case 'defRPr':
                defRPr = readRunPr(r, child, DRAWINGML_MAIN_NS, 'INVALID_CHART', path);
                break;
            case 'bodyPr':
                bodyPr = readBodyPr(r, child, DRAWINGML_MAIN_NS, 'INVALID_CHART', path);
                break;
            case 'extLst':
                extLst = readExtensions(r, path);
                break;
        }
    });
    if (!lnRef || !fillRef || !effectRef || !fontRef)
        invalid(path, `Missing required style reference in <cs:${tag.name}>`);
    return {
        mods: modifiers,
        lnRef,
        lineWidthScale,
        fillRef,
        effectRef,
        fontRef,
        spPr,
        defRPr,
        bodyPr,
        extLst,
    };
}

function readMarker(r: XmlReader, tag: XmlStartTag, path: string): ChartStyleMarkerLayout {
    const raw = tag.attr('symbol');
    const symbol =
        raw === undefined ? undefined : markerSymbols.find((item) => item === trimXmlWs(raw));
    if (raw !== undefined && symbol === undefined)
        invalid(path, 'Invalid symbol on <cs:dataPointMarkerLayout>');
    const text = tag.attr('size');
    const size =
        text === undefined
            ? undefined
            : parseUnsignedInt(text, '<cs:dataPointMarkerLayout size>', 'INVALID_CHART', path, 72);
    if (size !== undefined && size < 2) invalid(path, 'Invalid size on <cs:dataPointMarkerLayout>');
    r.readChildren((child) => {
        if (child.namespace === CHART_STYLE_NS || child.namespace === DRAWINGML_MAIN_NS)
            invalid(path, 'Unexpected child in <cs:dataPointMarkerLayout>');
    });
    return { symbol, size };
}

/** 读取图表样式声明，不展开主题、配色或格式覆盖。 @public */
export function parseChartStylePart(part: Part): ChartStylePart {
    const path = part.path;
    const ctx = new PartParseContext(path);
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.namespace !== CHART_STYLE_NS || root.name !== 'chartStyle')
            invalid(path, 'Expected <cs:chartStyle> root');
        const rawId = root.attr('id');
        const id =
            rawId === undefined
                ? undefined
                : parseUnsignedInt(rawId, '<cs:chartStyle id>', 'INVALID_CHART', path);
        const entries = new Map<string, ChartStyleEntry>();
        let dataPointMarkerLayout: ChartStyleMarkerLayout | undefined;
        let extLst: readonly DrawingExtension[] = [];
        let last = -1;
        r.readChildren((tag) => {
            if (tag.namespace !== CHART_STYLE_NS && tag.namespace !== DRAWINGML_MAIN_NS) return;
            const index = styleOrder.indexOf(tag.name);
            if (tag.namespace !== CHART_STYLE_NS || index <= last)
                invalid(path, `Unexpected or misplaced <${tag.name}>`);
            last = index;
            if (tag.name === 'dataPointMarkerLayout')
                dataPointMarkerLayout = readMarker(r, tag, path);
            else if (tag.name === 'extLst') extLst = readExtensions(r, path);
            else entries.set(tag.name, readEntry(r, tag, ctx));
        });
        const required = (name: string) =>
            entries.get(name) ?? invalid(path, `Missing <cs:${name}> in <cs:chartStyle>`);
        return {
            ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()),
            id,
            axisTitle: required('axisTitle'),
            categoryAxis: required('categoryAxis'),
            chartArea: required('chartArea'),
            dataLabel: required('dataLabel'),
            dataLabelCallout: entries.get('dataLabelCallout'),
            dataPoint: required('dataPoint'),
            dataPoint3D: required('dataPoint3D'),
            dataPointLine: required('dataPointLine'),
            dataPointMarker: required('dataPointMarker'),
            dataPointMarkerLayout,
            dataPointWireframe: required('dataPointWireframe'),
            dataTable: required('dataTable'),
            downBar: required('downBar'),
            dropLine: required('dropLine'),
            errorBar: required('errorBar'),
            floor: required('floor'),
            gridlineMajor: required('gridlineMajor'),
            gridlineMinor: required('gridlineMinor'),
            hiLoLine: required('hiLoLine'),
            leaderLine: required('leaderLine'),
            legend: required('legend'),
            plotArea: required('plotArea'),
            plotArea3D: required('plotArea3D'),
            seriesAxis: required('seriesAxis'),
            seriesLine: required('seriesLine'),
            title: required('title'),
            trendline: required('trendline'),
            trendlineLabel: required('trendlineLabel'),
            upBar: required('upBar'),
            valueAxis: required('valueAxis'),
            wall: required('wall'),
            extLst,
        };
    });
}
