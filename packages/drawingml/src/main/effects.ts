import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { type DrawingBlur, type DrawingFillOverlay, readBlipEffect } from './blip-effects.js';
import type { readDrawingFill } from './shape-props.js';

import { DRAWINGML_MAIN_STRICT_NS } from '../common/namespace.js';
import {
    parsePercentage,
    parsePositiveFixedAngle,
    parseSignedInt,
    parseXmlBoolean,
} from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';
import { parsePositiveCoordinate } from './geometry.js';
import { RECT_ALIGNMENTS, readToken } from './tokens.js';

/**
 * 内阴影（`a:innerShdw`，ECMA-376 Part 1 §20.1.8.40）。
 * 半径和距离为 EMU，方向为 1/60000 度。
 * @public
 */
export interface DrawingInnerShadow {
    readonly blurRad: number | undefined;
    readonly dist: number | undefined;
    readonly dir: number | undefined;
    readonly color: DrawingColor;
}

/**
 * 外阴影（`a:outerShdw`，ECMA-376 Part 1 §20.1.8.45）。
 * 半径和距离为 EMU，方向和倾斜角为 1/60000 度，缩放以千分之一百分点表示。
 * @public
 */
export interface DrawingOuterShadow {
    readonly blurRad: number | undefined;
    readonly dist: number | undefined;
    readonly dir: number | undefined;
    readonly sx: number | undefined;
    readonly sy: number | undefined;
    readonly kx: number | undefined;
    readonly ky: number | undefined;
    readonly algn: (typeof RECT_ALIGNMENTS)[number] | undefined;
    readonly rotWithShape: boolean | undefined;
    readonly color: DrawingColor;
}

const PRESET_SHADOWS = [
    'shdw1',
    'shdw2',
    'shdw3',
    'shdw4',
    'shdw5',
    'shdw6',
    'shdw7',
    'shdw8',
    'shdw9',
    'shdw10',
    'shdw11',
    'shdw12',
    'shdw13',
    'shdw14',
    'shdw15',
    'shdw16',
    'shdw17',
    'shdw18',
    'shdw19',
    'shdw20',
] as const;

/** 预设阴影（`a:prstShdw`，ECMA-376 Part 1 §20.1.8.49）。距离为 EMU，方向为 1/60000 度。 @public */
export interface DrawingPresetShadow {
    readonly prst: (typeof PRESET_SHADOWS)[number];
    readonly dist: number | undefined;
    readonly dir: number | undefined;
    readonly color: DrawingColor;
}

/**
 * 倒影（`a:reflection`，ECMA-376 Part 1 §20.1.8.50）。
 * 半径和距离为 EMU，角度为 1/60000 度，缩放、不透明度和位置以千分之一百分点表示。
 * @public
 */
export interface DrawingReflection {
    readonly blurRad: number | undefined;
    readonly dist: number | undefined;
    readonly dir: number | undefined;
    readonly sx: number | undefined;
    readonly sy: number | undefined;
    readonly kx: number | undefined;
    readonly ky: number | undefined;
    readonly algn: (typeof RECT_ALIGNMENTS)[number] | undefined;
    readonly rotWithShape: boolean | undefined;
    readonly stA: number | undefined;
    readonly stPos: number | undefined;
    readonly endA: number | undefined;
    readonly endPos: number | undefined;
    readonly fadeDir: number | undefined;
}

/**
 * 发光（`a:glow`，ECMA-376 Part 1 §20.1.8.32）。半径以 EMU 表示，省略时保留 undefined。
 * @public
 */
export interface DrawingGlow {
    readonly rad: number | undefined;
    readonly color: DrawingColor;
}

/**
 * 柔化边缘（`a:softEdge`，ECMA-376 Part 1 §20.1.8.53）。半径必填，以 EMU 表示。
 * @public
 */
export interface DrawingSoftEdge {
    readonly rad: number;
}

/**
 * 绘图效果列表（`a:effectLst`）。与效果图（`a:effectDag`）互斥。
 * @public
 */
export interface DrawingEffectList {
    readonly blur: DrawingBlur | undefined;
    readonly fillOverlay: DrawingFillOverlay | undefined;
    readonly glow: DrawingGlow | undefined;
    readonly innerShdw: DrawingInnerShadow | undefined;
    readonly outerShdw: DrawingOuterShadow | undefined;
    readonly prstShdw: DrawingPresetShadow | undefined;
    readonly reflection: DrawingReflection | undefined;
    readonly softEdge: DrawingSoftEdge | undefined;
}

const EFFECT_ORDER = [
    'blur',
    'fillOverlay',
    'glow',
    'innerShdw',
    'outerShdw',
    'prstShdw',
    'reflection',
    'softEdge',
];

export function readEffectList(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    readFill: typeof readDrawingFill,
): DrawingEffectList {
    let blur: DrawingBlur | undefined;
    let fillOverlay: DrawingFillOverlay | undefined;
    let previous = -1;
    let glow: DrawingGlow | undefined;
    let innerShdw: DrawingInnerShadow | undefined;
    let outerShdw: DrawingOuterShadow | undefined;
    let prstShdw: DrawingPresetShadow | undefined;
    let reflection: DrawingReflection | undefined;
    let softEdge: DrawingSoftEdge | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        const index = EFFECT_ORDER.indexOf(child.name);
        if (index <= previous) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected, duplicate or out-of-order <a:${child.name}> in <a:effectLst> in ${partPath}`,
                { path: partPath },
            );
        }
        previous = index;
        if (child.name === 'blur' || child.name === 'fillOverlay') {
            const effect = readBlipEffect(r, child, dmlNs, errorCode, partPath, readFill);
            if (effect.type === 'blur') blur = { rad: effect.rad, grow: effect.grow };
            else if (effect.type === 'fillOverlay')
                fillOverlay = { blend: effect.blend, fill: effect.fill };
        } else if (child.name === 'glow') {
            const raw = child.attr('rad');
            glow = {
                rad:
                    raw === undefined
                        ? undefined
                        : parsePositiveCoordinate(raw, '<a:glow rad>', errorCode, partPath),
                color: readDrawingColor(r, dmlNs, 'a:glow', errorCode, partPath),
            };
        } else if (child.name === 'innerShdw') {
            innerShdw = {
                ...readShadowAttributes(child, errorCode, partPath),
                color: readDrawingColor(r, dmlNs, 'a:innerShdw', errorCode, partPath),
            };
        } else if (child.name === 'outerShdw') {
            outerShdw = readOuterShadow(r, child, dmlNs, errorCode, partPath);
        } else if (child.name === 'prstShdw') {
            const prst = readToken(child, 'prst', PRESET_SHADOWS, errorCode, partPath);
            if (prst === undefined)
                throw new DrawingMlError(errorCode, `Missing prst on <a:prstShdw> in ${partPath}`, {
                    path: partPath,
                });
            prstShdw = {
                prst,
                ...readShadowOffset(child, errorCode, partPath),
                color: readDrawingColor(r, dmlNs, 'a:prstShdw', errorCode, partPath),
            };
        } else if (child.name === 'reflection') {
            reflection = readReflection(child, dmlNs, errorCode, partPath);
            readEmptyEffect(r, child, dmlNs, errorCode, partPath);
        } else if (child.name === 'softEdge') {
            const raw = child.attr('rad');
            if (raw === undefined)
                throw new DrawingMlError(errorCode, `Missing rad on <a:softEdge> in ${partPath}`, {
                    path: partPath,
                });
            softEdge = {
                rad: parsePositiveCoordinate(raw, '<a:softEdge rad>', errorCode, partPath),
            };
            readEmptyEffect(r, child, dmlNs, errorCode, partPath);
        }
    });
    return { blur, fillOverlay, glow, innerShdw, outerShdw, prstShdw, reflection, softEdge };
}

function readShadowAttributes(tag: XmlStartTag, errorCode: DrawingMlErrorCode, partPath: string) {
    const blurRad = tag.attr('blurRad');
    return {
        blurRad:
            blurRad === undefined
                ? undefined
                : parsePositiveCoordinate(blurRad, `<a:${tag.name} blurRad>`, errorCode, partPath),
        ...readShadowOffset(tag, errorCode, partPath),
    };
}

function readShadowOffset(tag: XmlStartTag, errorCode: DrawingMlErrorCode, partPath: string) {
    const dist = tag.attr('dist');
    const dir = tag.attr('dir');
    return {
        dist:
            dist === undefined
                ? undefined
                : parsePositiveCoordinate(dist, `<a:${tag.name} dist>`, errorCode, partPath),
        dir:
            dir === undefined
                ? undefined
                : parsePositiveFixedAngle(dir, `<a:${tag.name} dir>`, errorCode, partPath),
    };
}

function readEffectTransform(
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    function scale(name: 'sx' | 'sy') {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parsePercentage(
                  raw,
                  dmlNs === DRAWINGML_MAIN_STRICT_NS,
                  'percentage',
                  `<a:${tag.name} ${name}>`,
                  errorCode,
                  partPath,
              );
    }
    function skew(name: 'kx' | 'ky') {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseSignedInt(
                  raw,
                  `<a:${tag.name} ${name}>`,
                  errorCode,
                  partPath,
                  -5399999,
                  5399999,
              );
    }
    const rot = tag.attr('rotWithShape');
    return {
        ...readShadowAttributes(tag, errorCode, partPath),
        sx: scale('sx'),
        sy: scale('sy'),
        kx: skew('kx'),
        ky: skew('ky'),
        algn: readToken(tag, 'algn', RECT_ALIGNMENTS, errorCode, partPath),
        rotWithShape:
            rot === undefined
                ? undefined
                : parseXmlBoolean(rot, `<a:${tag.name} rotWithShape>`, errorCode, partPath),
    };
}

function readEmptyEffect(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    r.readChildren((sub) => {
        if (sub.namespace === dmlNs)
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${sub.name}> in <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
    });
}

function readReflection(
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingReflection {
    function percentage(name: 'stA' | 'stPos' | 'endA' | 'endPos') {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parsePercentage(
                  raw,
                  dmlNs === DRAWINGML_MAIN_STRICT_NS,
                  'positiveFixedPercentage',
                  `<a:reflection ${name}>`,
                  errorCode,
                  partPath,
              );
    }
    const fadeDir = tag.attr('fadeDir');
    return {
        ...readEffectTransform(tag, dmlNs, errorCode, partPath),
        stA: percentage('stA'),
        stPos: percentage('stPos'),
        endA: percentage('endA'),
        endPos: percentage('endPos'),
        fadeDir:
            fadeDir === undefined
                ? undefined
                : parsePositiveFixedAngle(fadeDir, '<a:reflection fadeDir>', errorCode, partPath),
    };
}

function readOuterShadow(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingOuterShadow {
    return {
        ...readEffectTransform(tag, dmlNs, errorCode, partPath),
        color: readDrawingColor(r, dmlNs, 'a:outerShdw', errorCode, partPath),
    };
}

const OTHER_EFFECTS = [
    'alphaBiLevel',
    'alphaCeiling',
    'alphaFloor',
    'alphaInv',
    'alphaMod',
    'alphaModFix',
    'alphaOutset',
    'alphaRepl',
    'biLevel',
    'blend',
    'blur',
    'clrChange',
    'clrRepl',
    'duotone',
    'fill',
    'fillOverlay',
    'glow',
    'grayscl',
    'hsl',
    'innerShdw',
    'lum',
    'prstShdw',
    'reflection',
    'relOff',
    'softEdge',
    'tint',
    'xfrm',
] as const;

/** 效果图中的声明。其他效果仅保留种类，载荷见所属部件的 XML。 @public */
export type DrawingEffectNode =
    | { readonly type: 'cont'; readonly container: DrawingEffectContainer }
    | { readonly type: 'effect'; readonly ref: string }
    | { readonly type: 'outerShdw'; readonly shadow: DrawingOuterShadow }
    | { readonly type: (typeof OTHER_EFFECTS)[number] };

/** 效果图或嵌套容器，保留原始名称与引用顺序，不计算效果。 @public */
export interface DrawingEffectContainer {
    readonly type: 'sib' | 'tree' | undefined;
    readonly name: string | undefined;
    readonly effects: readonly DrawingEffectNode[];
}

const MAX_CONTAINER_DEPTH = 32;
export function readEffectContainer(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    depth = 0,
): DrawingEffectContainer {
    const fail = (reason: string): never => {
        throw new DrawingMlError(errorCode, `${reason} in ${partPath}`, { path: partPath });
    };
    if (depth > MAX_CONTAINER_DEPTH)
        fail(`Effect container nesting exceeds ${MAX_CONTAINER_DEPTH}`);
    const type = readToken(tag, 'type', ['sib', 'tree'] as const, errorCode, partPath);
    const name = tag.attr('name');
    const effects: DrawingEffectNode[] = [];
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        switch (child.name) {
            case 'cont':
                effects.push({
                    type: 'cont',
                    container: readEffectContainer(r, child, dmlNs, errorCode, partPath, depth + 1),
                });
                break;
            case 'effect': {
                const ref = child.attr('ref') ?? fail('Missing ref on <a:effect>');
                readEmptyEffect(r, child, dmlNs, errorCode, partPath);
                effects.push({ type: 'effect', ref });
                break;
            }
            case 'outerShdw':
                effects.push({
                    type: 'outerShdw',
                    shadow: readOuterShadow(r, child, dmlNs, errorCode, partPath),
                });
                break;
            default: {
                const kind =
                    OTHER_EFFECTS.find((key) => key === child.name) ??
                    fail(`Unexpected <a:${child.name}> in <a:${tag.name}>`);
                effects.push({ type: kind });
            }
        }
    });
    return { type, name, effects };
}
