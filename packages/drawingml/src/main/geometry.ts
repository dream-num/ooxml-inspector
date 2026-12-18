import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { DRAWINGML_MAIN_STRICT_NS } from '../common/namespace.js';
import {
    parseAngle,
    parsePercentage,
    parseSignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';

const EMU_COORD_PATTERN = /^[+-]?\d+$/;
export const UNIVERSAL_MEASURE_PATTERN = /^-?[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)$/;
export const MIN_COORD_EMU = -27273042329600;
export const MAX_COORD_EMU = 27273042316900;

/**
 * DrawingML 坐标值（`ST_Coordinate`：EMU 整数或带单位的 `ST_UniversalMeasure` 字符串）。
 * @public
 */
export type DrawingCoordinate = number | string;

/**
 * 二维坐标点（`CT_Point2D`，ECMA-376 Part 1 §20.1.7.5）。
 * @public
 */
export interface DrawingPoint2D {
    readonly x: DrawingCoordinate;
    readonly y: DrawingCoordinate;
}

/**
 * 二维非负尺寸（`CT_PositiveSize2D`，单位 EMU，ECMA-376 Part 1 §20.1.7.6）。
 * @public
 */
export interface DrawingSize2D {
    readonly cx: number;
    readonly cy: number;
}

/**
 * 2D 变换（`CT_Transform2D`，ECMA-376 Part 1 §20.1.7.6）。
 * @public
 */
export interface DrawingTransform2D {
    readonly off: DrawingPoint2D | undefined;
    readonly ext: DrawingSize2D | undefined;
    readonly rot: number | undefined;
    readonly flipH: boolean | undefined;
    readonly flipV: boolean | undefined;
}

/**
 * 组合图形 2D 变换（`CT_GroupTransform2D`，ECMA-376 Part 1 §20.1.7.5）。
 * @public
 */
export interface DrawingGroupTransform2D extends DrawingTransform2D {
    readonly chOff: DrawingPoint2D | undefined;
    readonly chExt: DrawingSize2D | undefined;
}

/**
 * 相对矩形裁剪/填充边距（`CT_RelativeRect`，单位千分之一百分点，ECMA-376 Part 1 §20.1.8.56）。
 * @public
 */
export interface DrawingRelativeRect {
    readonly l: number | undefined;
    readonly t: number | undefined;
    readonly r: number | undefined;
    readonly b: number | undefined;
}

/**
 * 解析 `ST_Coordinate`（EMU 整数或带单位度量值）。
 * @public
 */
export function parseDrawingCoordinate(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingCoordinate {
    if (UNIVERSAL_MEASURE_PATTERN.test(raw)) {
        return raw;
    }
    const trimmed = trimXmlWs(raw);
    if (!EMU_COORD_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid coordinate ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < MIN_COORD_EMU || n > MAX_COORD_EMU) {
        throw new DrawingMlError(
            errorCode,
            `Coordinate out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

/**
 * 解析 `ST_PositiveCoordinate`（非负 EMU 整数）。
 * @public
 */
export function parsePositiveCoordinate(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): number {
    const trimmed = trimXmlWs(raw);
    if (!EMU_COORD_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid positive coordinate ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > MAX_COORD_EMU) {
        throw new DrawingMlError(
            errorCode,
            `Positive coordinate out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

/**
 * 读取 `CT_Point2D` 元素属性（`x` / `y`）。
 * @public
 */
export function readDrawingPoint2D(
    tag: XmlStartTag,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingPoint2D {
    const rawX = tag.attr('x');
    const rawY = tag.attr('y');
    if (rawX === undefined || rawY === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required x/y attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        x: parseDrawingCoordinate(rawX, `${context} x`, errorCode, partPath),
        y: parseDrawingCoordinate(rawY, `${context} y`, errorCode, partPath),
    };
}

/**
 * 读取 `CT_PositiveSize2D` 元素属性（`cx` / `cy`）。
 * @public
 */
export function readDrawingSize2D(
    tag: XmlStartTag,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingSize2D {
    const rawCx = tag.attr('cx');
    const rawCy = tag.attr('cy');
    if (rawCx === undefined || rawCy === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required cx/cy attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        cx: parsePositiveCoordinate(rawCx, `${context} cx`, errorCode, partPath),
        cy: parsePositiveCoordinate(rawCy, `${context} cy`, errorCode, partPath),
    };
}

/**
 * 流式读取 `CT_Transform2D` 元素（不限定宿主元素名，支持 `a:xfrm` / `xdr:xfrm`）。
 * @public
 */
export function readDrawingTransform2D(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTransform2D {
    const rawRot = tag.attr('rot');
    const rawFlipH = tag.attr('flipH');
    const rawFlipV = tag.attr('flipV');
    const rot =
        rawRot !== undefined ? parseAngle(rawRot, '<xfrm rot>', errorCode, partPath) : undefined;
    const flipH =
        rawFlipH !== undefined
            ? parseXmlBoolean(rawFlipH, '<xfrm flipH>', errorCode, partPath)
            : undefined;
    const flipV =
        rawFlipV !== undefined
            ? parseXmlBoolean(rawFlipV, '<xfrm flipV>', errorCode, partPath)
            : undefined;

    let off: DrawingPoint2D | undefined;
    let ext: DrawingSize2D | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name === 'off' && stage === 0) {
            stage = 1;
            off = readDrawingPoint2D(child, '<a:off>', errorCode, partPath);
            return;
        }
        if (child.name === 'ext' && stage <= 1) {
            stage = 2;
            ext = readDrawingSize2D(child, '<a:ext>', errorCode, partPath);
            return;
        }
        throw new DrawingMlError(
            errorCode,
            `Unexpected or out-of-order element <a:${child.name}> in <xfrm> in ${partPath}`,
            { path: partPath },
        );
    });

    return { off, ext, rot, flipH, flipV };
}

/**
 * 流式读取 `CT_GroupTransform2D` 元素（`off`/`ext`/`chOff`/`chExt`）。
 * @public
 */
export function readDrawingGroupTransform2D(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingGroupTransform2D {
    const rawRot = tag.attr('rot');
    const rawFlipH = tag.attr('flipH');
    const rawFlipV = tag.attr('flipV');
    const rot =
        rawRot !== undefined ? parseAngle(rawRot, '<xfrm rot>', errorCode, partPath) : undefined;
    const flipH =
        rawFlipH !== undefined
            ? parseXmlBoolean(rawFlipH, '<xfrm flipH>', errorCode, partPath)
            : undefined;
    const flipV =
        rawFlipV !== undefined
            ? parseXmlBoolean(rawFlipV, '<xfrm flipV>', errorCode, partPath)
            : undefined;

    let off: DrawingPoint2D | undefined;
    let ext: DrawingSize2D | undefined;
    let chOff: DrawingPoint2D | undefined;
    let chExt: DrawingSize2D | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name === 'off' && stage === 0) {
            stage = 1;
            off = readDrawingPoint2D(child, '<a:off>', errorCode, partPath);
            return;
        }
        if (child.name === 'ext' && stage <= 1) {
            stage = 2;
            ext = readDrawingSize2D(child, '<a:ext>', errorCode, partPath);
            return;
        }
        if (child.name === 'chOff' && stage <= 2) {
            stage = 3;
            chOff = readDrawingPoint2D(child, '<a:chOff>', errorCode, partPath);
            return;
        }
        if (child.name === 'chExt' && stage <= 3) {
            stage = 4;
            chExt = readDrawingSize2D(child, '<a:chExt>', errorCode, partPath);
            return;
        }
        throw new DrawingMlError(
            errorCode,
            `Unexpected or out-of-order element <a:${child.name}> in group <xfrm> in ${partPath}`,
            { path: partPath },
        );
    });

    return { off, ext, chOff, chExt, rot, flipH, flipV };
}

/**
 * 读取 `CT_RelativeRect` 元素属性（`l`/`t`/`r`/`b`）。
 * @public
 */
export function readDrawingRelativeRect(
    tag: XmlStartTag,
    dmlNs: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingRelativeRect {
    const isStrict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
    const readSide = (side: 'l' | 't' | 'r' | 'b'): number | undefined => {
        const raw = tag.attr(side);
        return raw !== undefined
            ? parsePercentage(
                  raw,
                  isStrict,
                  'percentage',
                  `${context} ${side}`,
                  errorCode,
                  partPath,
              )
            : undefined;
    };
    return {
        l: readSide('l'),
        t: readSide('t'),
        r: readSide('r'),
        b: readSide('b'),
    };
}

/** 内部工具：解析 `ST_LineWidth`（`0..20116800` EMU）。 */
export function parseLineWidth(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): number {
    return parseSignedInt(raw, context, errorCode, partPath, 0, 20116800);
}
