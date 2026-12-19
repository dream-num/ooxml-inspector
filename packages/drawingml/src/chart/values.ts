import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import { readDrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';

const CHART_PCT_WITH_SYMBOL_PATTERN = /^(-?\d+)%$/;
const CHART_PCT_INT_PATTERN = /^-?\d+$/;
const XML_DOUBLE_PATTERN = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/**
 * 图表数值格式（`<c:numFmt>`，`CT_NumFmt`，ECMA-376 Part 1 §21.2.2.121）。
 * @public
 */
export interface ChartNumFmt {
    readonly formatCode: string;
    readonly sourceLinked: boolean | undefined;
}

/**
 * 图表手动布局（`<c:manualLayout>`，`CT_ManualLayout`，ECMA-376 Part 1 §21.2.2.95）。
 * @public
 */
export interface ChartManualLayout {
    readonly layoutTarget: 'inner' | 'outer' | undefined;
    readonly xMode: 'edge' | 'factor' | undefined;
    readonly yMode: 'edge' | 'factor' | undefined;
    readonly wMode: 'edge' | 'factor' | undefined;
    readonly hMode: 'edge' | 'factor' | undefined;
    readonly x: number | undefined;
    readonly y: number | undefined;
    readonly w: number | undefined;
    readonly h: number | undefined;
}

/**
 * 图表布局容器（`<c:layout>`，`CT_Layout`，ECMA-376 Part 1 §21.2.2.81）。
 * @public
 */
export interface ChartLayout {
    readonly manualLayout: ChartManualLayout | undefined;
}

/**
 * 图表网格线/引线等线条样式容器（`CT_ChartLines`，ECMA-376 Part 1 §21.2.2.99）。
 * @public
 */
export interface ChartLines {
    readonly spPr: DrawingShapeProperties | undefined;
}

const LAYOUT_TARGETS = new Set<string>(['inner', 'outer']);
const LAYOUT_MODES = new Set<string>(['edge', 'factor']);

/** 读取 `CT_Boolean`（`val` 省略时按 ECMA-376 默认为 `true`）。 */
export function readChartBoolean(tag: XmlStartTag, context: string, partPath: string): boolean {
    const raw = tag.attr('val');
    if (raw === undefined) {
        return true;
    }
    return parseXmlBoolean(raw, context, 'INVALID_CHART', partPath);
}

/** 读取 `CT_UnsignedInt`（或带范围限制的无符号整数元素）。 */
export function readChartUnsignedInt(
    tag: XmlStartTag,
    context: string,
    partPath: string,
    min?: number,
    max?: number,
    defaultVal?: number,
): number {
    const raw = tag.attr('val');
    if (raw === undefined) {
        if (defaultVal !== undefined) {
            return defaultVal;
        }
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required val attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = parseUnsignedInt(raw, context, 'INVALID_CHART', partPath);
    if ((min !== undefined && n < min) || (max !== undefined && n > max)) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Value out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n;
}

const INT32_MIN = -2147483648;
const UINT32_MAX = 4294967295;

/**
 * 读取图表坐标轴标识（`<c:axId>` / `<c:crossAx>`）。
 * XSD 声明为 `xsd:unsignedInt`（`0..4294967295`），但 PowerPoint 16 原生写出且桌面 PowerPoint/Excel
 * 重存均原样保留有符号 32 位负整数（`-2147483648..-1`），故接受两者并集并忠实保留原值。
 */
export function readChartAxisId(tag: XmlStartTag, context: string, partPath: string): number {
    return readChartSignedInt(tag, context, partPath, INT32_MIN, UINT32_MAX);
}

/** 读取有符号整数元素（如 `CT_RotX`，`[-90, 90]`）。 */
export function readChartSignedInt(
    tag: XmlStartTag,
    context: string,
    partPath: string,
    min: number,
    max: number,
    defaultVal?: number,
): number {
    const raw = tag.attr('val');
    if (raw === undefined) {
        if (defaultVal !== undefined) {
            return defaultVal;
        }
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required val attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const trimmed = trimXmlWs(raw);
    if (!/^[+-]?\d+$/.test(trimmed)) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Invalid integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < min || n > max) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Value out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n;
}

/** 解析有限 `xsd:double` 词法字面量（拒绝 `0x10`、`0b10`、`Infinity` 等非十进制写法）。 */
export function parseChartDoubleValue(
    raw: string,
    context: string,
    partPath: string,
    opts?: {
        readonly minExclusive?: number;
        readonly minInclusive?: number;
        readonly maxInclusive?: number;
    },
): number {
    const trimmed = trimXmlWs(raw);
    if (!XML_DOUBLE_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Invalid double ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isFinite(n)) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Invalid double ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    if (
        (opts?.minExclusive !== undefined && n <= opts.minExclusive) ||
        (opts?.minInclusive !== undefined && n < opts.minInclusive) ||
        (opts?.maxInclusive !== undefined && n > opts.maxInclusive)
    ) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Double out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n;
}

/** 读取 `CT_Double`（有限浮点数，支持可选下限/上限约束）。 */
export function readChartDouble(
    tag: XmlStartTag,
    context: string,
    partPath: string,
    opts?: {
        readonly minExclusive?: number;
        readonly minInclusive?: number;
        readonly maxInclusive?: number;
    },
): number {
    const raw = tag.attr('val');
    if (raw === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required val attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return parseChartDoubleValue(raw, context, partPath, opts);
}

/**
 * 读取 ChartML 整百分比类型（如 `ST_GapAmount`、`ST_Overlap`、`ST_HoleSize`、`ST_LblOffset`）：
 * - Strict 仅接受带 `%` 的整数百分比字符串（如 `"150%"`）；
 * - Transitional 同时接受带 `%` 字符串与裸整数（如 `"150"`）。
 * 统一返回整百分比数值（如 `150` 表示 150%）。
 */
export function readChartPercent(
    tag: XmlStartTag,
    isStrict: boolean,
    context: string,
    partPath: string,
    min: number,
    max: number,
    defaultVal?: number,
): number {
    const raw = tag.attr('val');
    if (raw === undefined) {
        if (defaultVal !== undefined) {
            return defaultVal;
        }
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required val attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const trimmed = trimXmlWs(raw);
    let numStr: string;
    const pctMatch = CHART_PCT_WITH_SYMBOL_PATTERN.exec(trimmed);
    if (pctMatch?.[1] !== undefined) {
        numStr = pctMatch[1];
    } else if (!isStrict && CHART_PCT_INT_PATTERN.test(trimmed)) {
        numStr = trimmed;
    } else {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Invalid chart percentage ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(numStr);
    if (!Number.isSafeInteger(n) || n < min || n > max) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Chart percentage out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n;
}

/** 读取 ChartML 枚举值属性（`val`）。 */
export function readChartEnum<T extends string>(
    tag: XmlStartTag,
    allowed: ReadonlySet<string>,
    context: string,
    partPath: string,
    defaultVal?: T,
): T {
    const raw = tag.attr('val');
    if (raw === undefined) {
        if (defaultVal !== undefined) {
            return defaultVal;
        }
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required val attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const trimmed = trimXmlWs(raw);
    if (!allowed.has(trimmed)) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Invalid value ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed as T;
}

/** 读取 `CT_RelId`（要求匹配 Strict/Transitional 对应 `r:id`）。 */
export function readChartRelId(
    tag: XmlStartTag,
    isStrict: boolean,
    context: string,
    partPath: string,
): string {
    const relNs = isStrict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const rId = tag.attr('id', relNs);
    if (rId === undefined || rId.length === 0) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required r:id attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return rId;
}

/** 读取 `<c:numFmt>`（`CT_NumFmt`）。 */
export function readChartNumFmt(tag: XmlStartTag, partPath: string): ChartNumFmt {
    const formatCode = tag.attr('formatCode');
    if (formatCode === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `Missing required formatCode attribute on <c:numFmt> in ${partPath}`,
            { path: partPath },
        );
    }
    const rawLinked = tag.attr('sourceLinked');
    const sourceLinked =
        rawLinked !== undefined
            ? parseXmlBoolean(rawLinked, '<c:numFmt sourceLinked>', 'INVALID_CHART', partPath)
            : undefined;
    return { formatCode, sourceLinked };
}

/** 流式读取 `<c:layout>`（`CT_Layout`）。 */
export function readChartLayout(r: XmlReader, cNs: string, partPath: string): ChartLayout {
    let manualLayout: ChartManualLayout | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (child.name === 'manualLayout') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:manualLayout> in <c:layout> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            manualLayout = readManualLayout(r, cNs, partPath);
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:extLst> in <c:layout> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
        }
    });

    return { manualLayout };
}

function readManualLayout(r: XmlReader, cNs: string, partPath: string): ChartManualLayout {
    let layoutTarget: 'inner' | 'outer' | undefined;
    let xMode: 'edge' | 'factor' | undefined;
    let yMode: 'edge' | 'factor' | undefined;
    let wMode: 'edge' | 'factor' | undefined;
    let hMode: 'edge' | 'factor' | undefined;
    let x: number | undefined;
    let y: number | undefined;
    let w: number | undefined;
    let h: number | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:manualLayout> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'layoutTarget':
                advance(1);
                layoutTarget = readChartEnum(
                    child,
                    LAYOUT_TARGETS,
                    '<c:layoutTarget>',
                    partPath,
                    'outer',
                );
                return;
            case 'xMode':
                advance(2);
                xMode = readChartEnum(child, LAYOUT_MODES, '<c:xMode>', partPath, 'factor');
                return;
            case 'yMode':
                advance(3);
                yMode = readChartEnum(child, LAYOUT_MODES, '<c:yMode>', partPath, 'factor');
                return;
            case 'wMode':
                advance(4);
                wMode = readChartEnum(child, LAYOUT_MODES, '<c:wMode>', partPath, 'factor');
                return;
            case 'hMode':
                advance(5);
                hMode = readChartEnum(child, LAYOUT_MODES, '<c:hMode>', partPath, 'factor');
                return;
            case 'x':
                advance(6);
                x = readChartDouble(child, '<c:x>', partPath);
                return;
            case 'y':
                advance(7);
                y = readChartDouble(child, '<c:y>', partPath);
                return;
            case 'w':
                advance(8);
                w = readChartDouble(child, '<c:w>', partPath);
                return;
            case 'h':
                advance(9);
                h = readChartDouble(child, '<c:h>', partPath);
                return;
            case 'extLst':
                advance(10);
                return;
        }
    });

    return { layoutTarget, xMode, yMode, wMode, hMode, x, y, w, h };
}

/** 流式读取 `CT_ChartLines`（如 `<c:majorGridlines>`、`<c:leaderLines>`）。 */
export function readChartLines(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartLines {
    let spPr: DrawingShapeProperties | undefined;
    r.readChildren((child) => {
        if (child.namespace === cNs && child.name === 'spPr') {
            if (spPr !== undefined) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:spPr> in chart lines element in ${partPath}`,
                    { path: partPath },
                );
            }
            spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
        }
    });
    return { spPr };
}
