import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseUnsignedInt } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import { readDrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import { readDrawingTextBody } from '../main/text-body.js';
import type { DrawingTextBody } from '../main/text-body.js';
import type { ChartParseContext } from './context.js';
import { readDataLabelsExtLst } from './data-labels-extensions.js';
import type { ChartDataLabelsExtension } from './data-labels-extensions.js';
import { readPointExtLst } from './point-extensions.js';
import type { ChartPointExtension } from './point-extensions.js';
import { readChartPictureOptions } from './surface.js';
import type { ChartPictureOptions } from './surface.js';
import {
    readChartBoolean,
    readChartDouble,
    readChartEnum,
    readChartLayout,
    readChartLines,
    readChartNumFmt,
    readChartUnsignedInt,
} from './values.js';
import type { ChartLayout, ChartLines, ChartNumFmt } from './values.js';

/**
 * 数值缓存项（`<c:pt>`，`CT_NumVal`，ECMA-376 Part 1 §21.2.2.150）。
 * @public
 */
export interface ChartNumVal {
    readonly idx: number;
    readonly v: string;
    readonly formatCode: string | undefined;
}

/**
 * 数值缓存/字面量列表（`CT_NumData`，ECMA-376 Part 1 §21.2.2.120）。
 * @public
 */
export interface ChartNumData {
    readonly formatCode: string | undefined;
    readonly ptCount: number | undefined;
    readonly pts: readonly ChartNumVal[];
}

/**
 * 数值公式引用（`<c:numRef>`，`CT_NumRef`，ECMA-376 Part 1 §21.2.2.123）。
 * @public
 */
export interface ChartNumRef {
    readonly f: string;
    readonly numCache: ChartNumData | undefined;
}

/**
 * 数值数据源（`CT_NumDataSource`，ECMA-376 Part 1 §21.2.2.224）。
 * @public
 */
export type ChartNumDataSource =
    | { readonly type: 'numRef'; readonly numRef: ChartNumRef }
    | { readonly type: 'numLit'; readonly numLit: ChartNumData };

/**
 * 字符串缓存项（`<c:pt>`，`CT_StrVal`，ECMA-376 Part 1 §21.2.2.151）。
 * @public
 */
export interface ChartStrVal {
    readonly idx: number;
    readonly v: string;
}

/**
 * 字符串缓存/字面量列表（`CT_StrData`，ECMA-376 Part 1 §21.2.2.199）。
 * @public
 */
export interface ChartStrData {
    readonly ptCount: number | undefined;
    readonly pts: readonly ChartStrVal[];
}

/**
 * 字符串公式引用（`<c:strRef>`，`CT_StrRef`，ECMA-376 Part 1 §21.2.2.201）。
 * @public
 */
export interface ChartStrRef {
    readonly f: string;
    readonly strCache: ChartStrData | undefined;
}

/**
 * 多级分类字符串缓存（`CT_MultiLvlStrData`，ECMA-376 Part 1 §21.2.2.114）。
 * @public
 */
export interface ChartMultiLvlStrData {
    readonly ptCount: number | undefined;
    readonly lvls: readonly (readonly ChartStrVal[])[];
}

/**
 * 多级分类字符串公式引用（`<c:multiLvlStrRef>`，`CT_MultiLvlStrRef`，ECMA-376 Part 1 §21.2.2.115）。
 * @public
 */
export interface ChartMultiLvlStrRef {
    readonly f: string;
    readonly multiLvlStrCache: ChartMultiLvlStrData | undefined;
}

/**
 * 坐标轴/分类数据源（`CT_AxDataSource`，ECMA-376 Part 1 §21.2.2.24）。
 * @public
 */
export type ChartAxDataSource =
    | { readonly type: 'multiLvlStrRef'; readonly multiLvlStrRef: ChartMultiLvlStrRef }
    | { readonly type: 'numRef'; readonly numRef: ChartNumRef }
    | { readonly type: 'numLit'; readonly numLit: ChartNumData }
    | { readonly type: 'strRef'; readonly strRef: ChartStrRef }
    | { readonly type: 'strLit'; readonly strLit: ChartStrData };

/**
 * 系列标题文本（`CT_SerTx`，ECMA-376 Part 1 §21.2.2.215）。
 * @public
 */
export type ChartSerTx =
    | { readonly type: 'strRef'; readonly strRef: ChartStrRef }
    | { readonly type: 'v'; readonly v: string };

/**
 * 标题/标签文本（`CT_Tx`，ECMA-376 Part 1 §21.2.2.214）。
 * @public
 */
export type ChartTx =
    | { readonly type: 'strRef'; readonly strRef: ChartStrRef }
    | { readonly type: 'rich'; readonly rich: DrawingTextBody };

/**
 * 图表/坐标轴标题（`<c:title>`，`CT_Title`，ECMA-376 Part 1 §21.2.2.210）。
 * @public
 */
export interface ChartTitle {
    readonly tx: ChartTx | undefined;
    readonly layout: ChartLayout | undefined;
    readonly overlay: boolean | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
}

/**
 * 数据点标记样式（`ST_MarkerStyle`，ECMA-376 Part 1 §21.2.3.27）。
 * @public
 */
export type ChartMarkerStyle =
    | 'circle'
    | 'dash'
    | 'diamond'
    | 'dot'
    | 'none'
    | 'picture'
    | 'plus'
    | 'square'
    | 'star'
    | 'triangle'
    | 'x'
    | 'auto';

/**
 * 数据点标记（`<c:marker>`，`CT_Marker`，ECMA-376 Part 1 §21.2.2.106）。
 * @public
 */
export interface ChartMarker {
    readonly symbol: ChartMarkerStyle | undefined;
    readonly size: number | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
}

/**
 * 单数据点覆写（`<c:dPt>`，`CT_DPt`，ECMA-376 Part 1 §21.2.2.52）。
 * @public
 */
export interface ChartDataPoint {
    readonly idx: number;
    readonly invertIfNegative: boolean | undefined;
    readonly marker: ChartMarker | undefined;
    readonly bubble3D: boolean | undefined;
    readonly explosion: number | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly extLst: readonly ChartPointExtension[];
    readonly pictureOptions: ChartPictureOptions | undefined;
}

/**
 * 数据标签位置（`ST_DLblPos`，ECMA-376 Part 1 §21.2.3.12）。
 * @public
 */
export type ChartDataLabelPos =
    | 'bestFit'
    | 'b'
    | 'ctr'
    | 'inBase'
    | 'inEnd'
    | 'l'
    | 'outEnd'
    | 'r'
    | 't';

/**
 * 单点数据标签（`<c:dLbl>`，`CT_DLbl`，ECMA-376 Part 1 §21.2.2.47）。
 * @public
 */
export interface ChartDataLabel {
    readonly idx: number;
    readonly delete: boolean | undefined;
    readonly layout: ChartLayout | undefined;
    readonly tx: ChartTx | undefined;
    readonly numFmt: ChartNumFmt | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly dLblPos: ChartDataLabelPos | undefined;
    readonly showLegendKey: boolean | undefined;
    readonly showVal: boolean | undefined;
    readonly showCatName: boolean | undefined;
    readonly showSerName: boolean | undefined;
    readonly showPercent: boolean | undefined;
    readonly showBubbleSize: boolean | undefined;
    readonly separator: string | undefined;
    readonly extLst: readonly ChartPointExtension[];
}

/**
 * 数据标签集合（`<c:dLbls>`，`CT_DLbls`，ECMA-376 Part 1 §21.2.2.49）。
 * @public
 */
export interface ChartDataLabels {
    readonly dLbls: readonly ChartDataLabel[];
    readonly delete: boolean | undefined;
    readonly numFmt: ChartNumFmt | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly dLblPos: ChartDataLabelPos | undefined;
    readonly showLegendKey: boolean | undefined;
    readonly showVal: boolean | undefined;
    readonly showCatName: boolean | undefined;
    readonly showSerName: boolean | undefined;
    readonly showPercent: boolean | undefined;
    readonly showBubbleSize: boolean | undefined;
    readonly separator: string | undefined;
    readonly showLeaderLines: boolean | undefined;
    readonly leaderLines: ChartLines | undefined;
    readonly extLst: readonly ChartDataLabelsExtension[];
}

/**
 * 趋势线标签（`<c:trendlineLbl>`，`CT_TrendlineLbl`，ECMA-376 Part 1 §21.2.2.212）。
 * @public
 */
export interface ChartTrendlineLabel {
    readonly layout: ChartLayout | undefined;
    readonly tx: ChartTx | undefined;
    readonly numFmt: ChartNumFmt | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
}

/**
 * 趋势线（`<c:trendline>`，`CT_Trendline`，ECMA-376 Part 1 §21.2.2.211）。
 * @public
 */
export interface ChartTrendline {
    readonly name: string | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly trendlineType: 'exp' | 'linear' | 'log' | 'movingAvg' | 'poly' | 'power';
    readonly order: number | undefined;
    readonly period: number | undefined;
    readonly forward: number | undefined;
    readonly backward: number | undefined;
    readonly intercept: number | undefined;
    readonly dispRSqr: boolean | undefined;
    readonly dispEq: boolean | undefined;
    readonly trendlineLbl: ChartTrendlineLabel | undefined;
}

/**
 * 误差线（`<c:errBars>`，`CT_ErrBars`，ECMA-376 Part 1 §21.2.2.55）。
 * @public
 */
export interface ChartErrorBars {
    readonly errDir: 'x' | 'y' | undefined;
    readonly errBarType: 'both' | 'minus' | 'plus';
    readonly errValType: 'cust' | 'fixedVal' | 'percentage' | 'stdDev' | 'stdErr';
    readonly noEndCap: boolean | undefined;
    readonly plus: ChartNumDataSource | undefined;
    readonly minus: ChartNumDataSource | undefined;
    readonly val: number | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
}

const MARKER_STYLES = new Set<string>([
    'circle',
    'dash',
    'diamond',
    'dot',
    'none',
    'picture',
    'plus',
    'square',
    'star',
    'triangle',
    'x',
    'auto',
]);
const DLBL_POSITIONS = new Set<string>([
    'bestFit',
    'b',
    'ctr',
    'inBase',
    'inEnd',
    'l',
    'outEnd',
    'r',
    't',
]);
const TRENDLINE_TYPES = new Set<string>(['exp', 'linear', 'log', 'movingAvg', 'poly', 'power']);
const ERR_DIRS = new Set<string>(['x', 'y']);
const ERR_BAR_TYPES = new Set<string>(['both', 'minus', 'plus']);
const ERR_VAL_TYPES = new Set<string>(['cust', 'fixedVal', 'percentage', 'stdDev', 'stdErr']);

function readNumPt(r: XmlReader, tag: XmlStartTag, cNs: string, partPath: string): ChartNumVal {
    const rawIdx = tag.attr('idx');
    if (rawIdx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required idx attribute on <c:pt> in ${partPath}`,
            { path: partPath },
        );
    }
    const idx = parseUnsignedInt(rawIdx, '<c:pt idx>', 'INVALID_CHART', partPath);
    const formatCode = tag.attr('formatCode');
    let v: string | undefined;
    r.readChildren((child) => {
        if (child.namespace === cNs && child.name === 'v') {
            if (v !== undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:v> element in <c:pt> in ${partPath}`,
                    { path: partPath },
                );
            }
            v = r.readText();
        }
    });
    if (v === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:pt> requires a <c:v> element in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, v, formatCode };
}

function readStrPt(r: XmlReader, tag: XmlStartTag, cNs: string, partPath: string): ChartStrVal {
    const rawIdx = tag.attr('idx');
    if (rawIdx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required idx attribute on <c:pt> in ${partPath}`,
            { path: partPath },
        );
    }
    const idx = parseUnsignedInt(rawIdx, '<c:pt idx>', 'INVALID_CHART', partPath);
    let v: string | undefined;
    r.readChildren((child) => {
        if (child.namespace === cNs && child.name === 'v') {
            if (v !== undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:v> element in <c:pt> in ${partPath}`,
                    { path: partPath },
                );
            }
            v = r.readText();
        }
    });
    if (v === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:pt> requires a <c:v> element in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, v };
}

export function readNumData(r: XmlReader, cNs: string, partPath: string): ChartNumData {
    let formatCode: string | undefined;
    let ptCount: number | undefined;
    const pts: ChartNumVal[] = [];
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'formatCode':
                if (stage >= 1) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:formatCode> in numData in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                formatCode = r.readText();
                return;
            case 'ptCount':
                if (stage >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:ptCount> in numData in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                ptCount = readChartUnsignedInt(child, '<c:ptCount>', partPath);
                return;
            case 'pt':
                if (stage >= 4) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Out-of-order <c:pt> in numData in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                pts.push(readNumPt(r, child, cNs, partPath));
                return;
            case 'extLst':
                if (stage >= 4) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:extLst> in numData in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 4;
                return;
        }
    });

    return { formatCode, ptCount, pts };
}

export function readNumRef(r: XmlReader, cNs: string, partPath: string): ChartNumRef {
    let f: string | undefined;
    let numCache: ChartNumData | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'f':
                if (stage >= 1) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:f> in <c:numRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                f = r.readText();
                return;
            case 'numCache':
                if (stage >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:numCache> in <c:numRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                numCache = readNumData(r, cNs, partPath);
                return;
            case 'extLst':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:extLst> in <c:numRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                return;
        }
    });

    if (f === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:numRef> requires a <c:f> formula element in ${partPath}`,
            { path: partPath },
        );
    }
    return { f, numCache };
}

export function readStrData(r: XmlReader, cNs: string, partPath: string): ChartStrData {
    let ptCount: number | undefined;
    const pts: ChartStrVal[] = [];
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'ptCount':
                if (stage >= 1) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:ptCount> in strData in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                ptCount = readChartUnsignedInt(child, '<c:ptCount>', partPath);
                return;
            case 'pt':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Out-of-order <c:pt> in strData in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                pts.push(readStrPt(r, child, cNs, partPath));
                return;
            case 'extLst':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:extLst> in strData in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                return;
        }
    });

    return { ptCount, pts };
}

export function readStrRef(r: XmlReader, cNs: string, partPath: string): ChartStrRef {
    let f: string | undefined;
    let strCache: ChartStrData | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'f':
                if (stage >= 1) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:f> in <c:strRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                f = r.readText();
                return;
            case 'strCache':
                if (stage >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:strCache> in <c:strRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                strCache = readStrData(r, cNs, partPath);
                return;
            case 'extLst':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:extLst> in <c:strRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                return;
        }
    });

    if (f === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:strRef> requires a <c:f> formula element in ${partPath}`,
            { path: partPath },
        );
    }
    return { f, strCache };
}

export function readMultiLvlStrData(
    r: XmlReader,
    cNs: string,
    partPath: string,
): ChartMultiLvlStrData {
    let ptCount: number | undefined;
    const lvls: (readonly ChartStrVal[])[] = [];
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'ptCount':
                if (stage >= 1) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:ptCount> in <c:multiLvlStrCache> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                ptCount = readChartUnsignedInt(child, '<c:ptCount>', partPath);
                return;
            case 'lvl': {
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Out-of-order <c:lvl> in <c:multiLvlStrCache> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                const pts: ChartStrVal[] = [];
                r.readChildren((sub) => {
                    if (sub.namespace === cNs && sub.name === 'pt') {
                        pts.push(readStrPt(r, sub, cNs, partPath));
                    }
                });
                lvls.push(pts);
                return;
            }
            case 'extLst':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:extLst> in <c:multiLvlStrCache> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                return;
        }
    });

    return { ptCount, lvls };
}

function readMultiLvlStrRef(r: XmlReader, cNs: string, partPath: string): ChartMultiLvlStrRef {
    let f: string | undefined;
    let multiLvlStrCache: ChartMultiLvlStrData | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        switch (child.name) {
            case 'f':
                if (stage >= 1) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:f> in <c:multiLvlStrRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                f = r.readText();
                return;
            case 'multiLvlStrCache':
                if (stage >= 2) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate or out-of-order <c:multiLvlStrCache> in <c:multiLvlStrRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                multiLvlStrCache = readMultiLvlStrData(r, cNs, partPath);
                return;
            case 'extLst':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Duplicate <c:extLst> in <c:multiLvlStrRef> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                return;
        }
    });

    if (f === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:multiLvlStrRef> requires a <c:f> formula element in ${partPath}`,
            { path: partPath },
        );
    }
    return { f, multiLvlStrCache };
}

export function readNumDataSource(
    r: XmlReader,
    cNs: string,
    parentName: string,
    partPath: string,
): ChartNumDataSource {
    let source: ChartNumDataSource | undefined;
    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (source !== undefined) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `<c:${parentName}> must contain exactly one numeric data source in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.name === 'numRef') {
            source = { type: 'numRef', numRef: readNumRef(r, cNs, partPath) };
        } else if (child.name === 'numLit') {
            source = { type: 'numLit', numLit: readNumData(r, cNs, partPath) };
        } else {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected element <c:${child.name}> in <c:${parentName}> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    if (source === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:${parentName}> requires <c:numRef> or <c:numLit> in ${partPath}`,
            { path: partPath },
        );
    }
    return source;
}

export function readAxDataSource(
    r: XmlReader,
    cNs: string,
    parentName: string,
    partPath: string,
): ChartAxDataSource {
    let source: ChartAxDataSource | undefined;
    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (source !== undefined) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `<c:${parentName}> must contain exactly one axis data source in ${partPath}`,
                { path: partPath },
            );
        }
        switch (child.name) {
            case 'multiLvlStrRef':
                source = {
                    type: 'multiLvlStrRef',
                    multiLvlStrRef: readMultiLvlStrRef(r, cNs, partPath),
                };
                return;
            case 'numRef':
                source = { type: 'numRef', numRef: readNumRef(r, cNs, partPath) };
                return;
            case 'numLit':
                source = { type: 'numLit', numLit: readNumData(r, cNs, partPath) };
                return;
            case 'strRef':
                source = { type: 'strRef', strRef: readStrRef(r, cNs, partPath) };
                return;
            case 'strLit':
                source = { type: 'strLit', strLit: readStrData(r, cNs, partPath) };
                return;
            default:
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Unexpected element <c:${child.name}> in <c:${parentName}> in ${partPath}`,
                    { path: partPath },
                );
        }
    });
    if (source === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:${parentName}> requires an axis data source child element in ${partPath}`,
            { path: partPath },
        );
    }
    return source;
}

export function readSerTx(r: XmlReader, cNs: string, partPath: string): ChartSerTx {
    let tx: ChartSerTx | undefined;
    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (tx !== undefined) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `<c:tx> in series must contain exactly one of <c:strRef> or <c:v> in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.name === 'strRef') {
            tx = { type: 'strRef', strRef: readStrRef(r, cNs, partPath) };
        } else if (child.name === 'v') {
            tx = { type: 'v', v: r.readText() };
        } else {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected element <c:${child.name}> in series <c:tx> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    if (tx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Series <c:tx> requires <c:strRef> or <c:v> in ${partPath}`,
            { path: partPath },
        );
    }
    return tx;
}

export function readChartTx(r: XmlReader, cNs: string, dmlNs: string, partPath: string): ChartTx {
    let tx: ChartTx | undefined;
    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (tx !== undefined) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `<c:tx> must contain exactly one of <c:strRef> or <c:rich> in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.name === 'strRef') {
            tx = { type: 'strRef', strRef: readStrRef(r, cNs, partPath) };
        } else if (child.name === 'rich') {
            tx = {
                type: 'rich',
                rich: readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath),
            };
        } else {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected element <c:${child.name}> in <c:tx> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    if (tx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:tx> requires <c:strRef> or <c:rich> in ${partPath}`,
            { path: partPath },
        );
    }
    return tx;
}

export function readChartTitle(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartTitle {
    let tx: ChartTx | undefined;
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
                    `Duplicate or out-of-order <c:${child.name}> in <c:title> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'tx':
                advance(1);
                tx = readChartTx(r, cNs, dmlNs, partPath);
                return;
            case 'layout':
                advance(2);
                layout = readChartLayout(r, cNs, partPath);
                return;
            case 'overlay':
                advance(3);
                overlay = readChartBoolean(child, '<c:overlay>', partPath);
                return;
            case 'spPr':
                advance(4);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                advance(5);
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'extLst':
                advance(6);
                return;
        }
    });

    return { tx, layout, overlay, spPr, txPr };
}

export function readChartMarker(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartMarker {
    let symbol: ChartMarkerStyle | undefined;
    let size: number | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:marker> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'symbol':
                advance(1);
                symbol = readChartEnum<ChartMarkerStyle>(
                    child,
                    MARKER_STYLES,
                    '<c:symbol>',
                    partPath,
                );
                return;
            case 'size':
                advance(2);
                size = readChartUnsignedInt(child, '<c:size>', partPath, 2, 72, 5);
                return;
            case 'spPr':
                advance(3);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'extLst':
                advance(4);
                return;
        }
    });

    return { symbol, size, spPr };
}

export function readChartDataPoint(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartDataPoint {
    let extLst: readonly ChartPointExtension[] = [];
    let idx: number | undefined;
    let invertIfNegative: boolean | undefined;
    let marker: ChartMarker | undefined;
    let bubble3D: boolean | undefined;
    let explosion: number | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let pictureOptions: ChartPictureOptions | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:dPt> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'idx':
                advance(1);
                idx = readChartUnsignedInt(child, '<c:idx>', partPath);
                return;
            case 'invertIfNegative':
                advance(2);
                invertIfNegative = readChartBoolean(child, '<c:invertIfNegative>', partPath);
                return;
            case 'marker':
                advance(3);
                marker = readChartMarker(r, cNs, dmlNs, partPath);
                return;
            case 'bubble3D':
                advance(4);
                bubble3D = readChartBoolean(child, '<c:bubble3D>', partPath);
                return;
            case 'explosion':
                advance(5);
                explosion = readChartUnsignedInt(child, '<c:explosion>', partPath);
                return;
            case 'spPr':
                advance(6);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'pictureOptions':
                advance(7);
                pictureOptions = readChartPictureOptions(r, cNs, partPath);
                return;
            case 'extLst':
                advance(8);
                extLst = readPointExtLst(r, cNs, partPath);
                return;
        }
    });

    if (idx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:dPt> requires an <c:idx> element in ${partPath}`,
            { path: partPath },
        );
    }
    return { idx, invertIfNegative, marker, bubble3D, explosion, spPr, pictureOptions, extLst };
}

export function readChartDataLabel(r: XmlReader, ctx: ChartParseContext): ChartDataLabel {
    const { cNs, dmlNs, path: partPath } = ctx;
    let extLst: readonly ChartPointExtension[] = [];
    let idx: number | undefined;
    let deleted: boolean | undefined;
    let layout: ChartLayout | undefined;
    let tx: ChartTx | undefined;
    let numFmt: ChartNumFmt | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let dLblPos: ChartDataLabelPos | undefined;
    let showLegendKey: boolean | undefined;
    let showVal: boolean | undefined;
    let showCatName: boolean | undefined;
    let showSerName: boolean | undefined;
    let showPercent: boolean | undefined;
    let showBubbleSize: boolean | undefined;
    let separator: string | undefined;
    let hasSharedGroup = false;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (child.name === 'idx') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:idx> in <c:dLbl> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            idx = readChartUnsignedInt(child, '<c:idx>', partPath);
            return;
        }
        if (child.name === 'delete') {
            if (hasSharedGroup || deleted !== undefined || stage >= 2) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Conflicting or duplicate <c:delete> in <c:dLbl> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 15;
            deleted = readChartBoolean(child, '<c:delete>', partPath);
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 16) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:extLst> in <c:dLbl> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 16;
            extLst = readPointExtLst(r, cNs, partPath);
            return;
        }
        if (deleted !== undefined) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `<c:dLbl> cannot mix <c:delete> with <c:${child.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        const advanceShared = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:dLbl> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
            hasSharedGroup = true;
        };
        switch (child.name) {
            case 'layout':
                advanceShared(2);
                layout = readChartLayout(r, cNs, partPath);
                return;
            case 'tx':
                advanceShared(3);
                tx = readChartTx(r, cNs, dmlNs, partPath);
                return;
            case 'numFmt':
                advanceShared(4);
                numFmt = readChartNumFmt(child, partPath);
                return;
            case 'spPr':
                advanceShared(5);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                advanceShared(6);
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'dLblPos':
                advanceShared(7);
                dLblPos = readChartEnum<ChartDataLabelPos>(
                    child,
                    DLBL_POSITIONS,
                    '<c:dLblPos>',
                    partPath,
                );
                return;
            case 'showLegendKey':
                advanceShared(8);
                showLegendKey = readChartBoolean(child, '<c:showLegendKey>', partPath);
                return;
            case 'showVal':
                advanceShared(9);
                showVal = readChartBoolean(child, '<c:showVal>', partPath);
                return;
            case 'showCatName':
                advanceShared(10);
                showCatName = readChartBoolean(child, '<c:showCatName>', partPath);
                return;
            case 'showSerName':
                advanceShared(11);
                showSerName = readChartBoolean(child, '<c:showSerName>', partPath);
                return;
            case 'showPercent':
                advanceShared(12);
                showPercent = readChartBoolean(child, '<c:showPercent>', partPath);
                return;
            case 'showBubbleSize':
                advanceShared(13);
                showBubbleSize = readChartBoolean(child, '<c:showBubbleSize>', partPath);
                return;
            case 'separator':
                advanceShared(14);
                separator = r.readText();
                return;
        }
    });

    if (idx === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:dLbl> requires an <c:idx> element in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        idx,
        delete: deleted,
        layout,
        tx,
        numFmt,
        spPr,
        txPr,
        dLblPos,
        showLegendKey,
        showVal,
        showCatName,
        showSerName,
        showPercent,
        showBubbleSize,
        separator,
        extLst,
    };
}

export function readChartDataLabels(r: XmlReader, ctx: ChartParseContext): ChartDataLabels {
    const { cNs, dmlNs, path: partPath } = ctx;
    const dLbls: ChartDataLabel[] = [];
    let deleted: boolean | undefined;
    let numFmt: ChartNumFmt | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let dLblPos: ChartDataLabelPos | undefined;
    let showLegendKey: boolean | undefined;
    let showVal: boolean | undefined;
    let showCatName: boolean | undefined;
    let showSerName: boolean | undefined;
    let showPercent: boolean | undefined;
    let showBubbleSize: boolean | undefined;
    let separator: string | undefined;
    let showLeaderLines: boolean | undefined;
    let leaderLines: ChartLines | undefined;
    let extLst: readonly ChartDataLabelsExtension[] = [];
    let hasSharedGroup = false;
    let warnedDeleteConflict = false;
    let stage = 0;

    const recordDeleteConflict = () => {
        if (!warnedDeleteConflict) {
            warnedDeleteConflict = true;
            ctx.warn(
                'CONFLICTING_ELEMENTS',
                `<c:dLbls> mixes <c:delete> with EG_DLblShared elements in ${partPath}`,
                { element: 'dLbls' },
            );
        }
    };

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (child.name === 'dLbl') {
            if (stage >= 2 || deleted !== undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Out-of-order <c:dLbl> in <c:dLbls> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            dLbls.push(readChartDataLabel(r, ctx));
            return;
        }
        if (child.name === 'delete') {
            if (deleted !== undefined || stage >= 16) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Conflicting or duplicate <c:delete> in <c:dLbls> in ${partPath}`,
                    { path: partPath },
                );
            }
            deleted = readChartBoolean(child, '<c:delete>', partPath);
            if (hasSharedGroup) {
                recordDeleteConflict();
            }
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 16) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:extLst> in <c:dLbls> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 16;
            extLst = readDataLabelsExtLst(r, cNs, dmlNs, partPath);
            return;
        }
        if (child.name === 'dLblPos') {
            if (dLblPos !== undefined || stage >= 16) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:dLblPos> in <c:dLbls> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (stage >= 5) {
                ctx.warn(
                    'OUT_OF_ORDER_ELEMENT',
                    `Out-of-order <c:dLblPos> in <c:dLbls> in ${partPath}`,
                    { element: 'dLblPos' },
                );
            } else {
                stage = 5;
            }
            hasSharedGroup = true;
            if (deleted !== undefined) {
                recordDeleteConflict();
            }
            dLblPos = readChartEnum<ChartDataLabelPos>(
                child,
                DLBL_POSITIONS,
                '<c:dLblPos>',
                partPath,
            );
            return;
        }
        const advanceShared = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:dLbls> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
            hasSharedGroup = true;
            if (deleted !== undefined) {
                recordDeleteConflict();
            }
        };
        switch (child.name) {
            case 'numFmt':
                advanceShared(2);
                numFmt = readChartNumFmt(child, partPath);
                return;
            case 'spPr':
                advanceShared(3);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                advanceShared(4);
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'showLegendKey':
                advanceShared(6);
                showLegendKey = readChartBoolean(child, '<c:showLegendKey>', partPath);
                return;
            case 'showVal':
                advanceShared(7);
                showVal = readChartBoolean(child, '<c:showVal>', partPath);
                return;
            case 'showCatName':
                advanceShared(8);
                showCatName = readChartBoolean(child, '<c:showCatName>', partPath);
                return;
            case 'showSerName':
                advanceShared(9);
                showSerName = readChartBoolean(child, '<c:showSerName>', partPath);
                return;
            case 'showPercent':
                advanceShared(10);
                showPercent = readChartBoolean(child, '<c:showPercent>', partPath);
                return;
            case 'showBubbleSize':
                advanceShared(11);
                showBubbleSize = readChartBoolean(child, '<c:showBubbleSize>', partPath);
                return;
            case 'separator':
                advanceShared(12);
                separator = r.readText();
                return;
            case 'showLeaderLines':
                advanceShared(13);
                showLeaderLines = readChartBoolean(child, '<c:showLeaderLines>', partPath);
                return;
            case 'leaderLines':
                advanceShared(14);
                leaderLines = readChartLines(r, cNs, dmlNs, partPath);
                return;
            default:
                if (deleted !== undefined) {
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `<c:dLbls> cannot mix <c:delete> with <c:${child.name}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                return;
        }
    });

    return {
        dLbls,
        delete: deleted,
        numFmt,
        spPr,
        txPr,
        dLblPos,
        showLegendKey,
        showVal,
        showCatName,
        showSerName,
        showPercent,
        showBubbleSize,
        separator,
        showLeaderLines,
        leaderLines,
        extLst,
    };
}

export function readChartTrendline(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartTrendline {
    let name: string | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let trendlineType: ChartTrendline['trendlineType'] | undefined;
    let order: number | undefined;
    let period: number | undefined;
    let forward: number | undefined;
    let backward: number | undefined;
    let intercept: number | undefined;
    let dispRSqr: boolean | undefined;
    let dispEq: boolean | undefined;
    let trendlineLbl: ChartTrendlineLabel | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:trendline> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'name':
                advance(1);
                name = r.readText();
                return;
            case 'spPr':
                advance(2);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'trendlineType':
                advance(3);
                trendlineType = readChartEnum(
                    child,
                    TRENDLINE_TYPES,
                    '<c:trendlineType>',
                    partPath,
                    'linear',
                );
                return;
            case 'order':
                advance(4);
                order = readChartUnsignedInt(child, '<c:order>', partPath, 2, 6, 2);
                return;
            case 'period':
                advance(5);
                period = readChartUnsignedInt(child, '<c:period>', partPath, 2, undefined, 2);
                return;
            case 'forward':
                advance(6);
                forward = readChartDouble(child, '<c:forward>', partPath);
                return;
            case 'backward':
                advance(7);
                backward = readChartDouble(child, '<c:backward>', partPath);
                return;
            case 'intercept':
                advance(8);
                intercept = readChartDouble(child, '<c:intercept>', partPath);
                return;
            case 'dispRSqr':
                advance(9);
                dispRSqr = readChartBoolean(child, '<c:dispRSqr>', partPath);
                return;
            case 'dispEq':
                advance(10);
                dispEq = readChartBoolean(child, '<c:dispEq>', partPath);
                return;
            case 'trendlineLbl':
                advance(11);
                trendlineLbl = readChartTrendlineLabel(r, cNs, dmlNs, partPath);
                return;
            case 'extLst':
                advance(12);
                return;
        }
    });

    if (trendlineType === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:trendline> requires <c:trendlineType> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        name,
        spPr,
        trendlineType,
        order,
        period,
        forward,
        backward,
        intercept,
        dispRSqr,
        dispEq,
        trendlineLbl,
    };
}

function readChartTrendlineLabel(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartTrendlineLabel {
    let layout: ChartLayout | undefined;
    let tx: ChartTx | undefined;
    let numFmt: ChartNumFmt | undefined;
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
                    `Duplicate or out-of-order <c:${child.name}> in <c:trendlineLbl> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'layout':
                advance(1);
                layout = readChartLayout(r, cNs, partPath);
                return;
            case 'tx':
                advance(2);
                tx = readChartTx(r, cNs, dmlNs, partPath);
                return;
            case 'numFmt':
                advance(3);
                numFmt = readChartNumFmt(child, partPath);
                return;
            case 'spPr':
                advance(4);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                advance(5);
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'extLst':
                advance(6);
                return;
            default:
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Unexpected element <c:${child.name}> in <c:trendlineLbl> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    return { layout, tx, numFmt, spPr, txPr };
}

export function readChartErrorBars(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartErrorBars {
    let errDir: 'x' | 'y' | undefined;
    let errBarType: ChartErrorBars['errBarType'] | undefined;
    let errValType: ChartErrorBars['errValType'] | undefined;
    let noEndCap: boolean | undefined;
    let plus: ChartNumDataSource | undefined;
    let minus: ChartNumDataSource | undefined;
    let val: number | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:errBars> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'errDir':
                advance(1);
                errDir = readChartEnum<'x' | 'y'>(child, ERR_DIRS, '<c:errDir>', partPath);
                return;
            case 'errBarType':
                advance(2);
                errBarType = readChartEnum(
                    child,
                    ERR_BAR_TYPES,
                    '<c:errBarType>',
                    partPath,
                    'both',
                );
                return;
            case 'errValType':
                advance(3);
                errValType = readChartEnum(
                    child,
                    ERR_VAL_TYPES,
                    '<c:errValType>',
                    partPath,
                    'fixedVal',
                );
                return;
            case 'noEndCap':
                advance(4);
                noEndCap = readChartBoolean(child, '<c:noEndCap>', partPath);
                return;
            case 'plus':
                advance(5);
                plus = readNumDataSource(r, cNs, 'plus', partPath);
                return;
            case 'minus':
                advance(6);
                minus = readNumDataSource(r, cNs, 'minus', partPath);
                return;
            case 'val':
                advance(7);
                val = readChartDouble(child, '<c:val>', partPath);
                return;
            case 'spPr':
                advance(8);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'extLst':
                advance(9);
                return;
        }
    });

    if (errBarType === undefined || errValType === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:errBars> requires <c:errBarType> and <c:errValType> in ${partPath}`,
            { path: partPath },
        );
    }
    return { errDir, errBarType, errValType, noEndCap, plus, minus, val, spPr };
}
