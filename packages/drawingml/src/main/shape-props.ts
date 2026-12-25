import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import type { PartParseContext } from '../common/diagnostics.js';
import { type DrawingExtension, readDrawingExtLst } from '../common/ext-lst.js';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    matchesNamespace,
} from '../common/namespace.js';
import {
    parsePercentage,
    parsePositiveFixedAngle,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readBlip } from './blip.js';
import type { DrawingBlip } from './blip.js';
import { readDrawingColor, readOptionalDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';
import { readEffectList } from './effects.js';
import type { DrawingEffectList } from './effects.js';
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
import { type DrawingScene3D, readDrawingScene3D } from './scene3d.js';
import {
    type DrawingCustomGeometry,
    type DrawingPresetGeometry,
    ShapeGeometryReader,
} from './shape-geometry.js';
import { type DrawingShape3D, readDrawingShape3D } from './shape3d.js';
import { RECT_ALIGNMENTS, readToken } from './tokens.js';

/**
 * 渐变停靠点（`<a:gs>`，ECMA-376 Part 1 §20.1.8.36）。
 * @public
 */
export interface DrawingGradientStop {
    readonly pos: number;
    readonly color: DrawingColor;
}

/**
 * 渐变方向与路径（`EG_ShadeProperties`，ECMA-376 Part 1 §20.1.8.41、§20.1.8.46）。
 * 线性渐变的角度以 1/60000 度为单位，路径渐变的矩形偏移以千分之一百分点为单位。
 * @public
 */
export type DrawingGradientShade =
    | {
          readonly type: 'lin';
          readonly ang: number | undefined;
          readonly scaled: boolean | undefined;
      }
    | {
          readonly type: 'path';
          readonly path: 'shape' | 'circle' | 'rect' | undefined;
          readonly fillToRect: DrawingRelativeRect | undefined;
      };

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
    readonly algn: (typeof RECT_ALIGNMENTS)[number] | undefined;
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
          readonly shade: DrawingGradientShade | undefined;
          readonly tileRect: DrawingRelativeRect | undefined;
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
    readonly extLst: readonly DrawingExtension[];
}

/** 形状属性扩展，隐藏格式与当前声明分开保留。 @public */
export type DrawingShapePropertiesExtension =
    | DrawingExtension
    | { readonly type: 'hiddenFill'; readonly uri: string; readonly fill: DrawingFill }
    | { readonly type: 'hiddenLine'; readonly uri: string; readonly ln: DrawingLineProperties }
    | {
          readonly type: 'hiddenEffects';
          readonly uri: string;
          /** Strict 宿主也可声明 Strict 效果列表。effectDag 分支为 undefined，图内容从所属 Part 的 XML Tree 读取。 */
          readonly effectLst: DrawingEffectList | undefined;
      };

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
    readonly effectLst: DrawingEffectList | undefined;
    readonly scene3d: DrawingScene3D | undefined;
    readonly sp3d: DrawingShape3D | undefined;
    readonly extLst: readonly DrawingShapePropertiesExtension[];
}

/**
 * 组合形状视觉属性（`CT_GroupShapeProperties`，ECMA-376 Part 1 §20.1.2.2.22）。
 * @public
 */
export interface DrawingGroupShapeProperties {
    readonly bwMode: string | undefined;
    readonly xfrm: DrawingGroupTransform2D | undefined;
    readonly fill: DrawingFill | undefined;
    readonly effectLst: DrawingEffectList | undefined;
    readonly scene3d: DrawingScene3D | undefined;
    /** 省略时为 undefined，显式空列表为 []。 */
    readonly extLst?: readonly DrawingExtension[];
}

/** 在 a:effectLst 开始标签处读取效果列表，复用宿主错误码与路径。 @public */
export function readDrawingEffectList(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingEffectList {
    return readEffectList(r, dmlNs, errorCode, partPath, readDrawingFill);
}

const FILL_NAMES = new Set<string>([
    'noFill',
    'solidFill',
    'gradFill',
    'blipFill',
    'pattFill',
    'grpFill',
]);
const TILE_FLIPS = ['none', 'x', 'y', 'xy'] as const;
const LINE_CAPS = new Set<string>(['rnd', 'sq', 'flat']);
const LINE_CMPDS = new Set<string>(['sng', 'dbl', 'thickThin', 'thinThick', 'tri']);
const LINE_ALGNS = new Set<string>(['ctr', 'in']);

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
        case 'gradFill':
            return readGradientFill(r, tag, dmlNs, errorCode, partPath);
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

function readGradientFill(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): Extract<DrawingFill, { type: 'gradFill' }> {
    const flip = readToken(tag, 'flip', TILE_FLIPS, errorCode, partPath);
    const rawRot = tag.attr('rotWithShape');
    const rotWithShape =
        rawRot === undefined
            ? undefined
            : parseXmlBoolean(rawRot, '<a:gradFill rotWithShape>', errorCode, partPath);
    const stops: DrawingGradientStop[] = [];
    let shade: DrawingGradientShade | undefined;
    let tileRect: DrawingRelativeRect | undefined;

    function unexpected(child: XmlStartTag, parent: string): never {
        throw new DrawingMlError(
            errorCode,
            `Unexpected or out-of-order <a:${child.name}> in <a:${parent}> in ${partPath}`,
            { path: partPath },
        );
    }

    function readLeaf(name: string): void {
        r.readChildren((item) => {
            if (item.namespace === dmlNs) unexpected(item, name);
        });
    }

    function readStops(): void {
        r.readChildren((gs) => {
            if (gs.namespace !== dmlNs) return;
            if (gs.name !== 'gs') unexpected(gs, 'gsLst');
            const rawPos = gs.attr('pos');
            if (rawPos === undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Missing required pos attribute on <a:gs> in ${partPath}`,
                    { path: partPath },
                );
            }
            const pos = parsePercentage(
                rawPos,
                dmlNs === DRAWINGML_MAIN_STRICT_NS,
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
    }

    function readRect(rect: XmlStartTag): DrawingRelativeRect {
        const value = readDrawingRelativeRect(rect, dmlNs, `<a:${rect.name}>`, errorCode, partPath);
        readLeaf(rect.name);
        return value;
    }

    // CT_GradientFillProperties 的顺序为 gsLst?、(lin | path)?、tileRect?。
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (tileRect !== undefined) unexpected(child, 'gradFill');
        if (child.name === 'tileRect') {
            tileRect = readRect(child);
            return;
        }
        if (shade !== undefined) unexpected(child, 'gradFill');
        if (child.name === 'gsLst' && stops.length === 0) {
            readStops();
        } else if (child.name === 'lin') {
            const ang = child.attr('ang');
            const scaled = child.attr('scaled');
            shade = {
                type: 'lin',
                ang:
                    ang === undefined
                        ? undefined
                        : parsePositiveFixedAngle(ang, '<a:lin ang>', errorCode, partPath),
                scaled:
                    scaled === undefined
                        ? undefined
                        : parseXmlBoolean(scaled, '<a:lin scaled>', errorCode, partPath),
            };
            readLeaf('lin');
        } else if (child.name === 'path') {
            const path = readToken(
                child,
                'path',
                ['shape', 'circle', 'rect'] as const,
                errorCode,
                partPath,
            );
            let fillToRect: DrawingRelativeRect | undefined;
            r.readChildren((rect) => {
                if (rect.namespace !== dmlNs) return;
                if (rect.name !== 'fillToRect' || fillToRect !== undefined)
                    unexpected(rect, 'path');
                fillToRect = readRect(rect);
            });
            shade = { type: 'path', path, fillToRect };
        } else {
            unexpected(child, 'gradFill');
        }
    });
    return { type: 'gradFill', stops, flip, rotWithShape, shade, tileRect };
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
                blip = readBlip(r, child, dmlNs, errorCode, partPath, readDrawingFill);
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
    return readLine(r, tag, dmlNs, errorCode, partPath);
}

function readLine(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    hidden?: { ctx: PartParseContext | undefined },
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
    let extLst: readonly DrawingExtension[] = [];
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
            child.name === 'pattFill' ||
            (hidden?.ctx !== undefined && child.name === 'grpFill')
        ) {
            if (stage >= 1) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order fill <a:${child.name}> in <a:ln> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (child.name === 'grpFill') {
                hidden?.ctx?.warn('UNEXPECTED_ELEMENT', 'Unexpected grpFill in hiddenLine', {
                    element: 'grpFill',
                });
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
            extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
            return;
        }
        if (hidden)
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in hiddenLine in ${partPath}`,
                { path: partPath },
            );
    });

    return { w, cap, cmpd, algn, fill, dash, join, headEnd, tailEnd, extLst };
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

const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main';
const HIDDEN_FORMATS = new Map<string, 'hiddenFill' | 'hiddenLine' | 'hiddenEffects'>([
    ['{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}', 'hiddenFill'],
    ['{91240B29-F687-4F45-9708-019B960494DF}', 'hiddenLine'],
    ['{AF507438-7753-43E0-B8FC-AC1667EBCBE1}', 'hiddenEffects'],
]);

function readShapePropertiesExtensions(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    ctx: PartParseContext | undefined,
): readonly DrawingShapePropertiesExtension[] {
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in ${partPath}`, { path: partPath });
    }

    // MS-ODRAWXML §5.1 引用 Transitional DrawingML。
    function hiddenFill(): DrawingFill {
        let fill: DrawingFill | undefined;
        r.readChildren((child) => {
            if (child.namespace !== DRAWINGML_MAIN_NS) return;
            if (fill !== undefined || !isDrawingFillTag(child, DRAWINGML_MAIN_NS)) {
                invalid('Expected a single fill in <a14:hiddenFill>');
            }
            fill = readDrawingFill(r, child, DRAWINGML_MAIN_NS, errorCode, partPath);
        });
        return fill ?? invalid('Missing fill in <a14:hiddenFill>');
    }

    function hiddenEffects(): DrawingEffectList | undefined {
        let found = false;
        let effectLst: DrawingEffectList | undefined;
        r.readChildren((child) => {
            // Excel 的 Strict 绘图也会在 a14:hiddenEffects 内沿用宿主命名空间。
            if (child.namespace !== DRAWINGML_MAIN_NS && child.namespace !== dmlNs) return;
            if (found || (child.name !== 'effectLst' && child.name !== 'effectDag')) {
                invalid('Expected a single effectLst or effectDag in <a14:hiddenEffects>');
            }
            found = true;
            if (child.name === 'effectLst') {
                effectLst = readDrawingEffectList(r, child.namespace, errorCode, partPath);
            }
        });
        if (!found) invalid('Missing effectLst or effectDag in <a14:hiddenEffects>');
        return effectLst;
    }

    return readDrawingExtLst(
        r,
        dmlNs,
        true,
        errorCode,
        partPath,
        (uri): DrawingShapePropertiesExtension | undefined => {
            const type = HIDDEN_FORMATS.get(uri.toUpperCase());
            if (type === undefined) return undefined;
            let result: DrawingShapePropertiesExtension | undefined;
            r.readChildren((child) => {
                if (result !== undefined || child.namespace !== A14_NS || child.name !== type) {
                    invalid(`Expected a single <a14:${type}> in <a:ext>`);
                }
                switch (type) {
                    case 'hiddenFill':
                        result = { type, uri, fill: hiddenFill() };
                        return;
                    case 'hiddenEffects':
                        result = { type, uri, effectLst: hiddenEffects() };
                        return;
                    case 'hiddenLine':
                        result = {
                            type,
                            uri,
                            ln: readLine(r, child, DRAWINGML_MAIN_NS, errorCode, partPath, { ctx }),
                        };
                        return;
                }
            });
            return result ?? invalid(`Missing <a14:${type}> in <a:ext>`);
        },
    );
}

/**
 * 流式读取 `CT_ShapeProperties`（支持 `p:spPr`、`a:spPr`、`xdr:spPr`、`c:spPr`）。
 * 传入宿主解析上下文时允许隐藏线条中的非标组合填充并记录诊断，仅传路径时拒绝该声明。
 * @public
 */
export function readDrawingShapeProperties(
    r: XmlReader,
    tag: XmlStartTag,
    namespaces: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    part: string | PartParseContext,
): DrawingShapeProperties {
    const partPath = typeof part === 'string' ? part : part.path;
    const rawBwMode = tag.attr('bwMode');
    const bwMode = rawBwMode !== undefined ? trimXmlWs(rawBwMode) : undefined;

    let xfrm: DrawingTransform2D | undefined;
    let custGeom: DrawingCustomGeometry | undefined;
    let prstGeom: DrawingPresetGeometry | undefined;
    let fill: DrawingFill | undefined;
    let ln: DrawingLineProperties | undefined;
    let effectLst: DrawingEffectList | undefined;
    let scene3d: DrawingScene3D | undefined;
    let sp3d: DrawingShape3D | undefined;
    let extLst: readonly DrawingShapePropertiesExtension[] = [];
    // CT_ShapeProperties 顺序：1=xfrm, 2=(custGeom|prstGeom), 3=EG_FillProperties,
    // 4=ln, 5=(effectLst|effectDag), 6=scene3d, 7=sp3d, 8=extLst
    let stage = 0;

    r.readChildren((child) => {
        const dmlNs = child.namespace;
        if (!matchesNamespace(dmlNs, namespaces)) return;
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
            if (child.name === 'effectLst') {
                effectLst = readDrawingEffectList(r, dmlNs, errorCode, partPath);
            }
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
            scene3d = readDrawingScene3D(r, dmlNs, errorCode, partPath);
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
            sp3d = readDrawingShape3D(r, child, dmlNs, errorCode, partPath);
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
            extLst = readShapePropertiesExtensions(
                r,
                dmlNs,
                errorCode,
                partPath,
                typeof part === 'string' ? undefined : part,
            );
        }
    });

    return { bwMode, xfrm, custGeom, prstGeom, fill, ln, effectLst, scene3d, sp3d, extLst };
}

/**
 * 流式读取 `CT_GroupShapeProperties`（支持 `a:grpSpPr`、`xdr:grpSpPr`）。
 * @public
 */
export function readDrawingGroupShapeProperties(
    r: XmlReader,
    tag: XmlStartTag,
    namespaces: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingGroupShapeProperties {
    const rawBwMode = tag.attr('bwMode');
    const bwMode = rawBwMode !== undefined ? trimXmlWs(rawBwMode) : undefined;

    let xfrm: DrawingGroupTransform2D | undefined;
    let fill: DrawingFill | undefined;
    let effectLst: DrawingEffectList | undefined;
    let scene3d: DrawingScene3D | undefined;
    let extLst: DrawingGroupShapeProperties['extLst'];
    // CT_GroupShapeProperties 顺序：1=xfrm, 2=EG_FillProperties, 3=(effectLst|effectDag), 4=scene3d, 5=extLst
    let stage = 0;

    r.readChildren((child) => {
        const dmlNs = child.namespace;
        if (!matchesNamespace(dmlNs, namespaces)) return;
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
            if (child.name === 'effectLst') {
                effectLst = readDrawingEffectList(r, dmlNs, errorCode, partPath);
            }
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
            scene3d = readDrawingScene3D(r, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'sp3d') {
            throw new DrawingMlError(errorCode, `Unexpected <a:sp3d> in <grpSpPr> in ${partPath}`, {
                path: partPath,
            });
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
            extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
        }
    });

    return { bwMode, xfrm, fill, effectLst, scene3d, ...(extLst && { extLst }) };
}
