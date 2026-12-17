import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import {
    DRAWINGML_MAIN_STRICT_NS,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
} from '../common/namespace.js';
import { parsePercentage, parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readDrawingColor, readOptionalDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';
import {
    parseDrawingCoordinate,
    parseLineWidth,
    readDrawingGroupTransform2D,
    readDrawingRelativeRect,
    readDrawingTransform2D,
} from './geometry.js';
import type {
    DrawingCoordinate,
    DrawingGroupTransform2D,
    DrawingRelativeRect,
    DrawingTransform2D,
} from './geometry.js';
import {
    type DrawingCustomGeometry,
    type DrawingPresetGeometry,
    ShapeGeometryReader,
} from './shape-geometry.js';

/**
 * 非视觉图形属性（`CT_NonVisualDrawingProps` / `cNvPr`，ECMA-376 Part 1 §20.1.2.2.8）。
 * @public
 */
export interface DrawingNonVisualProps {
    readonly id: number;
    readonly name: string;
    readonly descr: string | undefined;
    readonly hidden: boolean | undefined;
    readonly title: string | undefined;
}

/**
 * 渐变停靠点（`<a:gs>`，ECMA-376 Part 1 §20.1.8.36）。
 * @public
 */
export interface DrawingGradientStop {
    readonly pos: number;
    readonly color: DrawingColor;
}

/**
 * 图片引用（`<a:blip>`，ECMA-376 Part 1 §20.1.8.13 `CT_Blip`）。
 * @public
 */
export interface DrawingBlip {
    readonly embed: string | undefined;
    readonly link: string | undefined;
    readonly cstate: 'email' | 'screen' | 'print' | 'hqprint' | 'none' | undefined;
}

/**
 * 拉伸填充属性（`<a:stretch>`，`CT_StretchInfoProperties`，ECMA-376 Part 1 §20.1.8.56）。
 * @public
 */
export interface DrawingStretchInfo {
    readonly fillRect: DrawingRelativeRect | undefined;
}

/**
 * 平铺填充属性（`<a:tile>`，`CT_TileInfoProperties`，ECMA-376 Part 1 §20.1.8.58）。
 * tx、ty 为 EMU 整数或带单位的坐标。sx、sy 按千分之一百分点表示。
 * @public
 */
export interface DrawingTileInfo {
    readonly tx: DrawingCoordinate | undefined;
    readonly ty: DrawingCoordinate | undefined;
    readonly sx: number | undefined;
    readonly sy: number | undefined;
    readonly flip: 'none' | 'x' | 'y' | 'xy' | undefined;
    readonly algn: 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br' | undefined;
}

/**
 * 图片填充属性（`CT_BlipFillProperties`，ECMA-376 Part 1 §20.1.8.14）。
 * @public
 */
export interface DrawingBlipFill {
    readonly dpi: number | undefined;
    readonly rotWithShape: boolean | undefined;
    readonly blip: DrawingBlip | undefined;
    readonly srcRect: DrawingRelativeRect | undefined;
    readonly tile: DrawingTileInfo | undefined;
    readonly stretch: DrawingStretchInfo | undefined;
}

/**
 * DrawingML 填充属性（`EG_FillProperties`，ECMA-376 Part 1 §20.1.8）。
 * @public
 */
export type DrawingFill =
    | { readonly type: 'noFill' }
    | { readonly type: 'solidFill'; readonly color: DrawingColor | undefined }
    | {
          readonly type: 'gradFill';
          readonly stops: readonly DrawingGradientStop[];
          readonly flip: DrawingTileInfo['flip'];
          readonly rotWithShape: boolean | undefined;
      }
    | { readonly type: 'blipFill'; readonly blipFill: DrawingBlipFill }
    | {
          readonly type: 'pattFill';
          readonly prst: string | undefined;
          readonly fgClr: DrawingColor | undefined;
          readonly bgClr: DrawingColor | undefined;
      }
    | { readonly type: 'grpFill' };

const PRESET_DASHES = [
    'solid',
    'dot',
    'dash',
    'lgDash',
    'dashDot',
    'lgDashDot',
    'lgDashDotDot',
    'sysDash',
    'sysDot',
    'sysDashDot',
    'sysDashDotDot',
] as const;

/**
 * 自定义虚线的线段与间隔（`a:ds`），以线宽的千分之一百分点表示。
 * @public
 */
export interface DrawingDashStop {
    readonly d: number;
    readonly sp: number;
}

/**
 * 线条的预设或自定义虚线（`EG_LineDashProperties`）。
 * @public
 */
export type DrawingLineDash =
    | { readonly type: 'prstDash'; readonly val: (typeof PRESET_DASHES)[number] | undefined }
    | { readonly type: 'custDash'; readonly ds: readonly DrawingDashStop[] };

/**
 * 线条连接方式（`EG_LineJoinProperties`）。斜接限制 lim 以千分之一百分点表示。
 * @public
 */
export type DrawingLineJoin =
    | { readonly type: 'round' }
    | { readonly type: 'bevel' }
    | { readonly type: 'miter'; readonly lim: number | undefined };

/**
 * 线条起点或终点的装饰（`CT_LineEndProperties`，ECMA-376 Part 1 §20.1.8.38、§20.1.8.57）。
 * @public
 */
export interface DrawingLineEndProperties {
    readonly type: 'none' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow' | undefined;
    readonly w: 'sm' | 'med' | 'lg' | undefined;
    readonly len: 'sm' | 'med' | 'lg' | undefined;
}

/**
 * DrawingML 线条属性（`<a:ln>`，`CT_LineProperties`，ECMA-376 Part 1 §20.1.2.2.24）。
 * @public
 */
export interface DrawingLineProperties {
    readonly w: number | undefined;
    readonly cap: 'rnd' | 'sq' | 'flat' | undefined;
    readonly cmpd: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri' | undefined;
    readonly algn: 'ctr' | 'in' | undefined;
    readonly fill: DrawingFill | undefined;
    readonly dash: DrawingLineDash | undefined;
    readonly join: DrawingLineJoin | undefined;
    readonly headEnd: DrawingLineEndProperties | undefined;
    readonly tailEnd: DrawingLineEndProperties | undefined;
}

/**
 * 形状视觉属性（`CT_ShapeProperties`，ECMA-376 Part 1 §20.1.2.2.35）。
 * @public
 */
export interface DrawingShapeProperties {
    readonly bwMode: string | undefined;
    readonly xfrm: DrawingTransform2D | undefined;
    readonly custGeom: DrawingCustomGeometry | undefined;
    readonly prstGeom: DrawingPresetGeometry | undefined;
    readonly fill: DrawingFill | undefined;
    readonly ln: DrawingLineProperties | undefined;
}

/**
 * 组合形状视觉属性（`CT_GroupShapeProperties`，ECMA-376 Part 1 §20.1.2.2.22）。
 * @public
 */
export interface DrawingGroupShapeProperties {
    readonly bwMode: string | undefined;
    readonly xfrm: DrawingGroupTransform2D | undefined;
    readonly fill: DrawingFill | undefined;
}

const FILL_NAMES = new Set<string>([
    'noFill',
    'solidFill',
    'gradFill',
    'blipFill',
    'pattFill',
    'grpFill',
]);
const BLIP_CSTATES = new Set<string>(['email', 'screen', 'print', 'hqprint', 'none']);
const TILE_FLIPS = ['none', 'x', 'y', 'xy'] as const;
const RECT_ALIGNMENTS = ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'] as const;
const LINE_CAPS = new Set<string>(['rnd', 'sq', 'flat']);
const LINE_CMPDS = new Set<string>(['sng', 'dbl', 'thickThin', 'thinThick', 'tri']);
const LINE_ALGNS = new Set<string>(['ctr', 'in']);

/**
 * 读取 `CT_NonVisualDrawingProps`（`cNvPr`）属性（不限定宿主元素命名空间）。
 * @public
 */
export function readNonVisualDrawingProps(
    tag: XmlStartTag,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingNonVisualProps {
    const rawId = tag.attr('id');
    const name = tag.attr('name');
    if (rawId === undefined || name === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required id/name attribute on <cNvPr> in ${partPath}`,
            { path: partPath },
        );
    }
    const id = parseUnsignedInt(rawId, '<cNvPr id>', errorCode, partPath);
    const rawHidden = tag.attr('hidden');
    const hidden =
        rawHidden !== undefined
            ? parseXmlBoolean(rawHidden, '<cNvPr hidden>', errorCode, partPath)
            : undefined;
    return {
        id,
        name,
        descr: tag.attr('descr'),
        hidden,
        title: tag.attr('title'),
    };
}

/**
 * 判断开始标签是否为 `EG_FillProperties` 填充元素之一。
 * @public
 */
export function isDrawingFillTag(tag: XmlStartTag, dmlNs: string): boolean {
    return tag.namespace === dmlNs && FILL_NAMES.has(tag.name);
}

/**
 * 流式读取单个 `EG_FillProperties` 元素（`noFill`/`solidFill`/`gradFill`/`blipFill`/`pattFill`/`grpFill`）。
 * @public
 */
export function readDrawingFill(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingFill {
    const isStrict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
    switch (tag.name) {
        case 'noFill':
            return { type: 'noFill' };
        case 'grpFill':
            return { type: 'grpFill' };
        case 'solidFill':
            return {
                type: 'solidFill',
                color: readOptionalDrawingColor(r, dmlNs, 'a:solidFill', errorCode, partPath),
            };
        case 'gradFill': {
            const flip = readToken(tag, 'flip', TILE_FLIPS, errorCode, partPath);
            const rawRot = tag.attr('rotWithShape');
            const rotWithShape =
                rawRot !== undefined
                    ? parseXmlBoolean(rawRot, '<a:gradFill rotWithShape>', errorCode, partPath)
                    : undefined;
            const stops: DrawingGradientStop[] = [];
            let seenGsLst = false;
            r.readChildren((child) => {
                if (child.namespace !== dmlNs || child.name !== 'gsLst') {
                    return;
                }
                if (seenGsLst) {
                    throw new DrawingMlError(
                        errorCode,
                        `Duplicate <a:gsLst> element in <a:gradFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                seenGsLst = true;
                r.readChildren((gsTag) => {
                    if (gsTag.namespace !== dmlNs || gsTag.name !== 'gs') {
                        return;
                    }
                    const rawPos = gsTag.attr('pos');
                    if (rawPos === undefined) {
                        throw new DrawingMlError(
                            errorCode,
                            `Missing required pos attribute on <a:gs> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    const pos = parsePercentage(
                        rawPos,
                        isStrict,
                        'positiveFixedPercentage',
                        '<a:gs pos>',
                        errorCode,
                        partPath,
                    );
                    const color = readDrawingColor(r, dmlNs, 'a:gs', errorCode, partPath);
                    stops.push({ pos, color });
                });
                if (stops.length < 2) {
                    throw new DrawingMlError(
                        errorCode,
                        `<a:gsLst> requires at least 2 <a:gs> gradient stops in ${partPath}`,
                        { path: partPath },
                    );
                }
            });
            return { type: 'gradFill', stops, flip, rotWithShape };
        }
        case 'blipFill':
            return {
                type: 'blipFill',
                blipFill: readDrawingBlipFill(r, tag, dmlNs, errorCode, partPath),
            };
        case 'pattFill': {
            const rawPrst = tag.attr('prst');
            const prst = rawPrst !== undefined ? trimXmlWs(rawPrst) : undefined;
            let fgClr: DrawingColor | undefined;
            let bgClr: DrawingColor | undefined;
            let stage = 0;
            r.readChildren((child) => {
                if (child.namespace !== dmlNs) {
                    return;
                }
                if (child.name === 'fgClr') {
                    if (stage >= 1) {
                        throw new DrawingMlError(
                            errorCode,
                            `Duplicate or out-of-order <a:fgClr> in <a:pattFill> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    stage = 1;
                    fgClr = readDrawingColor(r, dmlNs, 'a:fgClr', errorCode, partPath);
                } else if (child.name === 'bgClr') {
                    if (stage >= 2) {
                        throw new DrawingMlError(
                            errorCode,
                            `Duplicate <a:bgClr> in <a:pattFill> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    stage = 2;
                    bgClr = readDrawingColor(r, dmlNs, 'a:bgClr', errorCode, partPath);
                }
            });
            return { type: 'pattFill', prst, fgClr, bgClr };
        }
        default:
            throw new DrawingMlError(
                errorCode,
                `Unexpected fill element <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
    }
}

function readToken<T extends string>(
    tag: XmlStartTag,
    name: string,
    values: readonly T[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const token = trimXmlWs(raw);
    const value = values.find((v) => v === token);
    if (value === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Invalid ${name} ${JSON.stringify(raw)} on <a:${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    return value;
}

function readTileInfo(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTileInfo {
    function coordinate(name: 'tx' | 'ty') {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseDrawingCoordinate(raw, `<a:tile ${name}>`, errorCode, partPath);
    }
    function scale(name: 'sx' | 'sy') {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parsePercentage(
                  raw,
                  dmlNs === DRAWINGML_MAIN_STRICT_NS,
                  'percentage',
                  `<a:tile ${name}>`,
                  errorCode,
                  partPath,
              );
    }
    const tile = {
        tx: coordinate('tx'),
        ty: coordinate('ty'),
        sx: scale('sx'),
        sy: scale('sy'),
        flip: readToken(tag, 'flip', TILE_FLIPS, errorCode, partPath),
        algn: readToken(tag, 'algn', RECT_ALIGNMENTS, errorCode, partPath),
    };
    r.readChildren((child) => {
        if (child.namespace === dmlNs) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:tile> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    return tile;
}

/**
 * 流式读取 `CT_BlipFillProperties` 元素（支持 `a:blipFill` 与 `xdr:blipFill`）。
 * @public
 */
export function readDrawingBlipFill(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingBlipFill {
    const isStrict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
    const relNs = isStrict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;

    const rawDpi = tag.attr('dpi');
    const dpi =
        rawDpi !== undefined
            ? parseUnsignedInt(rawDpi, '<blipFill dpi>', errorCode, partPath)
            : undefined;
    const rawRot = tag.attr('rotWithShape');
    const rotWithShape =
        rawRot !== undefined
            ? parseXmlBoolean(rawRot, '<blipFill rotWithShape>', errorCode, partPath)
            : undefined;

    let blip: DrawingBlip | undefined;
    let srcRect: DrawingRelativeRect | undefined;
    let tile: DrawingTileInfo | undefined;
    let stretch: DrawingStretchInfo | undefined;
    // CT_BlipFillProperties 顺序：1=blip, 2=srcRect, 3=(tile|stretch)
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        switch (child.name) {
            case 'blip': {
                if (stage >= 1) {
                    throw new DrawingMlError(
                        errorCode,
                        `Duplicate or out-of-order <a:blip> in <blipFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                const embed = child.attr('embed', relNs);
                const link = child.attr('link', relNs);
                const rawCstate = child.attr('cstate');
                let cstate: DrawingBlip['cstate'];
                if (rawCstate !== undefined) {
                    const t = trimXmlWs(rawCstate);
                    if (!BLIP_CSTATES.has(t)) {
                        throw new DrawingMlError(
                            errorCode,
                            `Invalid cstate ${JSON.stringify(rawCstate)} on <a:blip> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    cstate = t as DrawingBlip['cstate'];
                }
                blip = { embed, link, cstate };
                return;
            }
            case 'srcRect':
                if (stage >= 2) {
                    throw new DrawingMlError(
                        errorCode,
                        `Duplicate or out-of-order <a:srcRect> in <blipFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                srcRect = readDrawingRelativeRect(child, dmlNs, '<a:srcRect>', errorCode, partPath);
                return;
            case 'stretch': {
                if (stage >= 3) {
                    throw new DrawingMlError(
                        errorCode,
                        `Conflicting or duplicate fill mode <a:stretch> in <blipFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                let fillRect: DrawingRelativeRect | undefined;
                r.readChildren((sub) => {
                    if (sub.namespace === dmlNs && sub.name === 'fillRect') {
                        if (fillRect !== undefined) {
                            throw new DrawingMlError(
                                errorCode,
                                `Duplicate <a:fillRect> in <a:stretch> in ${partPath}`,
                                { path: partPath },
                            );
                        }
                        fillRect = readDrawingRelativeRect(
                            sub,
                            dmlNs,
                            '<a:fillRect>',
                            errorCode,
                            partPath,
                        );
                    }
                });
                stretch = { fillRect };
                return;
            }
            case 'tile':
                if (stage >= 3) {
                    throw new DrawingMlError(
                        errorCode,
                        `Conflicting or duplicate fill mode <a:tile> in <blipFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                tile = readTileInfo(r, child, dmlNs, errorCode, partPath);
                return;
        }
    });

    return { dpi, rotWithShape, blip, srcRect, tile, stretch };
}

const LINE_END_TYPES = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'] as const;
const LINE_END_SIZES = ['sm', 'med', 'lg'] as const;

function readLineEnd(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingLineEndProperties {
    function attr<T extends string>(name: string, choices: readonly T[]): T | undefined {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const token = trimXmlWs(raw);
        const value = choices.find((item) => item === token);
        if (value === undefined) {
            throw new DrawingMlError(
                errorCode,
                `Invalid ${name} ${JSON.stringify(raw)} on <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        return value;
    }
    const type = attr('type', LINE_END_TYPES);
    const w = attr('w', LINE_END_SIZES);
    const len = attr('len', LINE_END_SIZES);
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        throw new DrawingMlError(
            errorCode,
            `Unexpected <a:${child.name}> in <a:${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    });
    return { type, w, len };
}

/**
 * 流式读取 `CT_LineProperties`（`<a:ln>`）。
 * @public
 */
export function readDrawingLineProperties(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingLineProperties {
    const rawW = tag.attr('w');
    const w =
        rawW !== undefined ? parseLineWidth(rawW, '<a:ln w>', errorCode, partPath) : undefined;

    const rawCap = tag.attr('cap');
    let cap: DrawingLineProperties['cap'];
    if (rawCap !== undefined) {
        const t = trimXmlWs(rawCap);
        if (!LINE_CAPS.has(t)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid cap ${JSON.stringify(rawCap)} on <a:ln> in ${partPath}`,
                { path: partPath },
            );
        }
        cap = t as DrawingLineProperties['cap'];
    }

    const rawCmpd = tag.attr('cmpd');
    let cmpd: DrawingLineProperties['cmpd'];
    if (rawCmpd !== undefined) {
        const t = trimXmlWs(rawCmpd);
        if (!LINE_CMPDS.has(t)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid cmpd ${JSON.stringify(rawCmpd)} on <a:ln> in ${partPath}`,
                { path: partPath },
            );
        }
        cmpd = t as DrawingLineProperties['cmpd'];
    }

    const rawAlgn = tag.attr('algn');
    let algn: DrawingLineProperties['algn'];
    if (rawAlgn !== undefined) {
        const t = trimXmlWs(rawAlgn);
        if (!LINE_ALGNS.has(t)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid algn ${JSON.stringify(rawAlgn)} on <a:ln> in ${partPath}`,
                { path: partPath },
            );
        }
        algn = t as DrawingLineProperties['algn'];
    }

    let fill: DrawingFill | undefined;
    let dash: DrawingLineDash | undefined;
    let join: DrawingLineJoin | undefined;
    let headEnd: DrawingLineEndProperties | undefined;
    let tailEnd: DrawingLineEndProperties | undefined;
    // CT_LineProperties 顺序：1=EG_LineFillProperties, 2=EG_LineDashProperties,
    // 3=EG_LineJoinProperties, 4=headEnd, 5=tailEnd, 6=extLst
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (
            child.name === 'noFill' ||
            child.name === 'solidFill' ||
            child.name === 'gradFill' ||
            child.name === 'pattFill'
        ) {
            if (stage >= 1) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order fill <a:${child.name}> in <a:ln> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            fill = readDrawingFill(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'prstDash' || child.name === 'custDash') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order dash <a:${child.name}> in <a:ln> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            if (child.name === 'prstDash') {
                dash = {
                    type: 'prstDash',
                    val: readToken(child, 'val', PRESET_DASHES, errorCode, partPath),
                };
                readLineLeaf(r, child, dmlNs, errorCode, partPath);
            } else {
                dash = { type: 'custDash', ds: readDashStops(r, dmlNs, errorCode, partPath) };
            }
            return;
        }
        if (child.name === 'round' || child.name === 'bevel' || child.name === 'miter') {
            if (stage >= 3) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order line join <a:${child.name}> in <a:ln> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 3;
            if (child.name === 'miter') {
                const lim = child.attr('lim');
                join = {
                    type: 'miter',
                    lim:
                        lim === undefined
                            ? undefined
                            : parsePercentage(
                                  lim,
                                  dmlNs === DRAWINGML_MAIN_STRICT_NS,
                                  'positivePercentage',
                                  '<a:miter lim>',
                                  errorCode,
                                  partPath,
                              ),
                };
            } else {
                join = { type: child.name };
            }
            readLineLeaf(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'headEnd') {
            if (stage >= 4) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:headEnd> in <a:ln> in ${partPath}`,
                    { path: partPath },
                );
            }
            headEnd = readLineEnd(r, child, dmlNs, errorCode, partPath);
            stage = 4;
            return;
        }
        if (child.name === 'tailEnd') {
            if (stage >= 5) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:tailEnd> in <a:ln> in ${partPath}`,
                    { path: partPath },
                );
            }
            tailEnd = readLineEnd(r, child, dmlNs, errorCode, partPath);
            stage = 5;
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 6) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate <a:extLst> in <a:ln> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 6;
        }
    });

    return { w, cap, cmpd, algn, fill, dash, join, headEnd, tailEnd };
}

function readLineLeaf(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): void {
    r.readChildren((child) => {
        if (child.namespace === dmlNs) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
    });
}

function readDashStops(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): readonly DrawingDashStop[] {
    const stops: DrawingDashStop[] = [];
    const strict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (child.name !== 'ds') {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:custDash> in ${partPath}`,
                { path: partPath },
            );
        }
        const d = child.attr('d');
        const sp = child.attr('sp');
        if (d === undefined || sp === undefined) {
            throw new DrawingMlError(errorCode, `<a:ds> requires d and sp in ${partPath}`, {
                path: partPath,
            });
        }
        stops.push({
            d: parsePercentage(d, strict, 'positivePercentage', '<a:ds d>', errorCode, partPath),
            sp: parsePercentage(sp, strict, 'positivePercentage', '<a:ds sp>', errorCode, partPath),
        });
        readLineLeaf(r, child, dmlNs, errorCode, partPath);
    });
    return stops;
}

/**
 * 流式读取 `CT_ShapeProperties`（支持 `a:spPr`、`xdr:spPr`、`c:spPr`）。
 * @public
 */
export function readDrawingShapeProperties(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingShapeProperties {
    const rawBwMode = tag.attr('bwMode');
    const bwMode = rawBwMode !== undefined ? trimXmlWs(rawBwMode) : undefined;

    let xfrm: DrawingTransform2D | undefined;
    let custGeom: DrawingCustomGeometry | undefined;
    let prstGeom: DrawingPresetGeometry | undefined;
    let fill: DrawingFill | undefined;
    let ln: DrawingLineProperties | undefined;
    // CT_ShapeProperties 顺序：1=xfrm, 2=(custGeom|prstGeom), 3=EG_FillProperties,
    // 4=ln, 5=(effectLst|effectDag), 6=scene3d, 7=sp3d, 8=extLst
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name === 'xfrm') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:xfrm> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            xfrm = readDrawingTransform2D(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'prstGeom' || child.name === 'custGeom') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    errorCode,
                    `Conflicting, duplicate, or out-of-order <a:${child.name}> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            const geometry = new ShapeGeometryReader(r, dmlNs, errorCode, partPath);
            if (child.name === 'prstGeom') prstGeom = geometry.readPreset(child);
            else custGeom = geometry.readCustom();
            return;
        }
        if (isDrawingFillTag(child, dmlNs)) {
            if (stage >= 3) {
                throw new DrawingMlError(
                    errorCode,
                    `Conflicting, duplicate, or out-of-order fill <a:${child.name}> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 3;
            fill = readDrawingFill(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'ln') {
            if (stage >= 4) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:ln> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 4;
            ln = readDrawingLineProperties(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'effectLst' || child.name === 'effectDag') {
            if (stage >= 5) {
                throw new DrawingMlError(
                    errorCode,
                    `Conflicting, duplicate, or out-of-order <a:${child.name}> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 5;
            return;
        }
        if (child.name === 'scene3d') {
            if (stage >= 6) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:scene3d> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 6;
            return;
        }
        if (child.name === 'sp3d') {
            if (stage >= 7) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:sp3d> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 7;
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 8) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate <a:extLst> in <spPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 8;
        }
    });

    return { bwMode, xfrm, custGeom, prstGeom, fill, ln };
}

/**
 * 流式读取 `CT_GroupShapeProperties`（支持 `a:grpSpPr`、`xdr:grpSpPr`）。
 * @public
 */
export function readDrawingGroupShapeProperties(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingGroupShapeProperties {
    const rawBwMode = tag.attr('bwMode');
    const bwMode = rawBwMode !== undefined ? trimXmlWs(rawBwMode) : undefined;

    let xfrm: DrawingGroupTransform2D | undefined;
    let fill: DrawingFill | undefined;
    // CT_GroupShapeProperties 顺序：1=xfrm, 2=EG_FillProperties, 3=(effectLst|effectDag), 4=scene3d, 5=extLst
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name === 'xfrm') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:xfrm> in <grpSpPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            xfrm = readDrawingGroupTransform2D(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (isDrawingFillTag(child, dmlNs)) {
            if (stage >= 2) {
                throw new DrawingMlError(
                    errorCode,
                    `Conflicting, duplicate, or out-of-order fill <a:${child.name}> in <grpSpPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            fill = readDrawingFill(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'effectLst' || child.name === 'effectDag') {
            if (stage >= 3) {
                throw new DrawingMlError(
                    errorCode,
                    `Conflicting, duplicate, or out-of-order <a:${child.name}> in <grpSpPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 3;
            return;
        }
        if (child.name === 'scene3d') {
            if (stage >= 4) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:scene3d> in <grpSpPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 4;
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 5) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate <a:extLst> in <grpSpPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 5;
        }
    });

    return { bwMode, xfrm, fill };
}
