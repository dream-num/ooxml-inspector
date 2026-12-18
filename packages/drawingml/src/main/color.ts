import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { DRAWINGML_MAIN_STRICT_NS } from '../common/namespace.js';
import {
    parseAngle,
    parseHexColorRgb,
    parsePercentage,
    parsePositiveFixedAngle,
    trimXmlWs,
} from '../common/values.js';
import type { PercentageKind } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';

/**
 * DrawingML 方案颜色枚举（`ST_SchemeColorVal`，ECMA-376 Part 1 §20.1.10.54）。
 * @public
 */
export type SchemeColorVal =
    | 'bg1'
    | 'tx1'
    | 'bg2'
    | 'tx2'
    | 'accent1'
    | 'accent2'
    | 'accent3'
    | 'accent4'
    | 'accent5'
    | 'accent6'
    | 'hlink'
    | 'folHlink'
    | 'phClr'
    | 'dk1'
    | 'lt1'
    | 'dk2'
    | 'lt2';

/**
 * DrawingML 系统颜色枚举（`ST_SystemColorVal`，ECMA-376 Part 1 §20.1.10.58）。
 * @public
 */
export type SystemColorVal =
    | 'scrollBar'
    | 'background'
    | 'activeCaption'
    | 'inactiveCaption'
    | 'menu'
    | 'window'
    | 'windowFrame'
    | 'menuText'
    | 'windowText'
    | 'captionText'
    | 'activeBorder'
    | 'inactiveBorder'
    | 'appWorkspace'
    | 'highlight'
    | 'highlightText'
    | 'btnFace'
    | 'btnShadow'
    | 'grayText'
    | 'btnText'
    | 'inactiveCaptionText'
    | 'btnHighlight'
    | '3dDkShadow'
    | '3dLight'
    | 'infoText'
    | 'infoBk'
    | 'hotLight'
    | 'gradientActiveCaption'
    | 'gradientInactiveCaption'
    | 'menuHighlight'
    | 'menuBar';

/**
 * DrawingML 颜色变换子元素（`EG_ColorTransform`，ECMA-376 Part 1 §20.1.2.3）。
 * 百分比类变换 `val` 统一折算为千分之一百分点（`100000 === 100%`）；角度类变换单位为 60,000 分之一度。
 * @public
 */
export type DrawingColorTransform =
    | { readonly type: 'comp' | 'inv' | 'gray' | 'gamma' | 'invGamma' }
    | {
          readonly type:
              | 'tint'
              | 'shade'
              | 'alpha'
              | 'alphaOff'
              | 'alphaMod'
              | 'hue'
              | 'hueOff'
              | 'hueMod'
              | 'sat'
              | 'satOff'
              | 'satMod'
              | 'lum'
              | 'lumOff'
              | 'lumMod'
              | 'red'
              | 'redOff'
              | 'redMod'
              | 'green'
              | 'greenOff'
              | 'greenMod'
              | 'blue'
              | 'blueOff'
              | 'blueMod';
          readonly val: number;
      };

/**
 * DrawingML 颜色定义（`EG_ColorChoice`，ECMA-376 Part 1 §20.1.2.3）。
 * @public
 */
export type DrawingColor =
    | {
          readonly type: 'srgbClr';
          readonly val: string;
          readonly transforms: readonly DrawingColorTransform[];
      }
    | {
          readonly type: 'scrgbClr';
          readonly r: number;
          readonly g: number;
          readonly b: number;
          readonly transforms: readonly DrawingColorTransform[];
      }
    | {
          readonly type: 'hslClr';
          readonly hue: number;
          readonly sat: number;
          readonly lum: number;
          readonly transforms: readonly DrawingColorTransform[];
      }
    | {
          readonly type: 'sysClr';
          readonly val: SystemColorVal;
          readonly lastClr: string | undefined;
          readonly transforms: readonly DrawingColorTransform[];
      }
    | {
          readonly type: 'schemeClr';
          readonly val: SchemeColorVal;
          readonly transforms: readonly DrawingColorTransform[];
      }
    | {
          readonly type: 'prstClr';
          readonly val: string;
          readonly transforms: readonly DrawingColorTransform[];
      };

const SCHEME_COLOR_VALS = new Set<string>([
    'bg1',
    'tx1',
    'bg2',
    'tx2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
    'phClr',
    'dk1',
    'lt1',
    'dk2',
    'lt2',
]);

const SYSTEM_COLOR_VALS = new Set<string>([
    'scrollBar',
    'background',
    'activeCaption',
    'inactiveCaption',
    'menu',
    'window',
    'windowFrame',
    'menuText',
    'windowText',
    'captionText',
    'activeBorder',
    'inactiveBorder',
    'appWorkspace',
    'highlight',
    'highlightText',
    'btnFace',
    'btnShadow',
    'grayText',
    'btnText',
    'inactiveCaptionText',
    'btnHighlight',
    '3dDkShadow',
    '3dLight',
    'infoText',
    'infoBk',
    'hotLight',
    'gradientActiveCaption',
    'gradientInactiveCaption',
    'menuHighlight',
    'menuBar',
]);

const PRESET_COLOR_VALS = new Set<string>([
    'aliceBlue',
    'antiqueWhite',
    'aqua',
    'aquamarine',
    'azure',
    'beige',
    'bisque',
    'black',
    'blanchedAlmond',
    'blue',
    'blueViolet',
    'brown',
    'burlyWood',
    'cadetBlue',
    'chartreuse',
    'chocolate',
    'coral',
    'cornflowerBlue',
    'cornsilk',
    'crimson',
    'cyan',
    'darkBlue',
    'darkCyan',
    'darkGoldenrod',
    'darkGray',
    'darkGrey',
    'darkGreen',
    'darkKhaki',
    'darkMagenta',
    'darkOliveGreen',
    'darkOrange',
    'darkOrchid',
    'darkRed',
    'darkSalmon',
    'darkSeaGreen',
    'darkSlateBlue',
    'darkSlateGray',
    'darkSlateGrey',
    'darkTurquoise',
    'darkViolet',
    'dkBlue',
    'dkCyan',
    'dkGoldenrod',
    'dkGray',
    'dkGrey',
    'dkGreen',
    'dkKhaki',
    'dkMagenta',
    'dkOliveGreen',
    'dkOrange',
    'dkOrchid',
    'dkRed',
    'dkSalmon',
    'dkSeaGreen',
    'dkSlateBlue',
    'dkSlateGray',
    'dkSlateGrey',
    'dkTurquoise',
    'dkViolet',
    'deepPink',
    'deepSkyBlue',
    'dimGray',
    'dimGrey',
    'dodgerBlue',
    'firebrick',
    'floralWhite',
    'forestGreen',
    'fuchsia',
    'gainsboro',
    'ghostWhite',
    'gold',
    'goldenrod',
    'gray',
    'grey',
    'green',
    'greenYellow',
    'honeydew',
    'hotPink',
    'indianRed',
    'indigo',
    'ivory',
    'khaki',
    'lavender',
    'lavenderBlush',
    'lawnGreen',
    'lemonChiffon',
    'lightBlue',
    'lightCoral',
    'lightCyan',
    'lightGoldenrodYellow',
    'lightGray',
    'lightGrey',
    'lightGreen',
    'lightPink',
    'lightSalmon',
    'lightSeaGreen',
    'lightSkyBlue',
    'lightSlateGray',
    'lightSlateGrey',
    'lightSteelBlue',
    'lightYellow',
    'ltBlue',
    'ltCoral',
    'ltCyan',
    'ltGoldenrodYellow',
    'ltGray',
    'ltGrey',
    'ltGreen',
    'ltPink',
    'ltSalmon',
    'ltSeaGreen',
    'ltSkyBlue',
    'ltSlateGray',
    'ltSlateGrey',
    'ltSteelBlue',
    'ltYellow',
    'lime',
    'limeGreen',
    'linen',
    'magenta',
    'maroon',
    'medAquamarine',
    'medBlue',
    'medOrchid',
    'medPurple',
    'medSeaGreen',
    'medSlateBlue',
    'medSpringGreen',
    'medTurquoise',
    'medVioletRed',
    'mediumAquamarine',
    'mediumBlue',
    'mediumOrchid',
    'mediumPurple',
    'mediumSeaGreen',
    'mediumSlateBlue',
    'mediumSpringGreen',
    'mediumTurquoise',
    'mediumVioletRed',
    'midnightBlue',
    'mintCream',
    'mistyRose',
    'moccasin',
    'navajoWhite',
    'navy',
    'oldLace',
    'olive',
    'oliveDrab',
    'orange',
    'orangeRed',
    'orchid',
    'paleGoldenrod',
    'paleGreen',
    'paleTurquoise',
    'paleVioletRed',
    'papayaWhip',
    'peachPuff',
    'peru',
    'pink',
    'plum',
    'powderBlue',
    'purple',
    'red',
    'rosyBrown',
    'royalBlue',
    'saddleBrown',
    'salmon',
    'sandyBrown',
    'seaGreen',
    'seaShell',
    'sienna',
    'silver',
    'skyBlue',
    'slateBlue',
    'slateGray',
    'slateGrey',
    'snow',
    'springGreen',
    'steelBlue',
    'tan',
    'teal',
    'thistle',
    'tomato',
    'turquoise',
    'violet',
    'wheat',
    'white',
    'whiteSmoke',
    'yellow',
    'yellowGreen',
]);

const COLOR_CHOICE_NAMES = new Set<string>([
    'srgbClr',
    'scrgbClr',
    'hslClr',
    'sysClr',
    'schemeClr',
    'prstClr',
]);

const PCT_TRANSFORM_KIND = new Map<string, PercentageKind>([
    ['tint', 'positiveFixedPercentage'],
    ['shade', 'positiveFixedPercentage'],
    ['alpha', 'positiveFixedPercentage'],
    ['alphaOff', 'fixedPercentage'],
    ['alphaMod', 'positivePercentage'],
    ['hueMod', 'positivePercentage'],
    ['sat', 'percentage'],
    ['satOff', 'percentage'],
    ['satMod', 'percentage'],
    ['lum', 'percentage'],
    ['lumOff', 'percentage'],
    ['lumMod', 'percentage'],
    ['red', 'percentage'],
    ['redOff', 'percentage'],
    ['redMod', 'percentage'],
    ['green', 'percentage'],
    ['greenOff', 'percentage'],
    ['greenMod', 'percentage'],
    ['blue', 'percentage'],
    ['blueOff', 'percentage'],
    ['blueMod', 'percentage'],
]);

const NO_VAL_TRANSFORMS = new Set<string>(['comp', 'inv', 'gray', 'gamma', 'invGamma']);

/**
 * 判断开始标签是否为 6 种 `EG_ColorChoice` 元素之一。
 * @public
 */
export function isDrawingColorTag(tag: XmlStartTag, dmlNs: string): boolean {
    return tag.namespace === dmlNs && COLOR_CHOICE_NAMES.has(tag.name);
}

/**
 * 在当前父元素下流式读取 0 或 1 个 `EG_ColorChoice` 子元素（供 `<a:solidFill/>` 等允许省略颜色的容器复用）。
 */
export function readOptionalDrawingColor(
    r: XmlReader,
    dmlNs: string,
    parentName: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingColor | undefined {
    let color: DrawingColor | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (color !== undefined) {
            throw new DrawingMlError(
                errorCode,
                `<${parentName}> must contain at most one color element in ${partPath}`,
                { path: partPath },
            );
        }
        color = readDrawingColorElement(r, child, dmlNs, errorCode, partPath);
    });
    return color;
}

/**
 * 流式读取 `CT_Color` 容器（恰好包含 1 个 `EG_ColorChoice` 子元素，如 `<a:dk1>`、`<a:gs>`）。
 * @public
 */
export function readDrawingColor(
    r: XmlReader,
    dmlNs: string,
    parentName: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingColor {
    const color = readOptionalDrawingColor(r, dmlNs, parentName, errorCode, partPath);
    if (color === undefined) {
        throw new DrawingMlError(
            errorCode,
            `<${parentName}> requires a color child element in ${partPath}`,
            { path: partPath },
        );
    }
    return color;
}

/**
 * 流式读取单个 `EG_ColorChoice` 元素（`a:srgbClr` / `a:scrgbClr` / `a:hslClr` / `a:sysClr` / `a:schemeClr` / `a:prstClr`）。
 * @public
 */
export function readDrawingColorElement(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingColor {
    if (tag.namespace !== dmlNs) {
        throw new DrawingMlError(
            errorCode,
            `Unexpected color element <${tag.name}> with namespace ${JSON.stringify(tag.namespace)} in ${partPath}`,
            { path: partPath },
        );
    }
    const isStrict = dmlNs === DRAWINGML_MAIN_STRICT_NS;

    switch (tag.name) {
        case 'srgbClr': {
            const rawVal = tag.attr('val');
            if (rawVal === undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Missing required val attribute on <a:srgbClr> in ${partPath}`,
                    { path: partPath },
                );
            }
            const val = parseHexColorRgb(rawVal, '<a:srgbClr val>', errorCode, partPath);
            const transforms = readColorTransforms(r, dmlNs, isStrict, errorCode, partPath);
            return { type: 'srgbClr', val, transforms };
        }
        case 'scrgbClr': {
            const rawR = tag.attr('r');
            const rawG = tag.attr('g');
            const rawB = tag.attr('b');
            if (rawR === undefined || rawG === undefined || rawB === undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Missing required r/g/b attribute on <a:scrgbClr> in ${partPath}`,
                    { path: partPath },
                );
            }
            const rv = parsePercentage(
                rawR,
                isStrict,
                'percentage',
                '<a:scrgbClr r>',
                errorCode,
                partPath,
            );
            const gv = parsePercentage(
                rawG,
                isStrict,
                'percentage',
                '<a:scrgbClr g>',
                errorCode,
                partPath,
            );
            const bv = parsePercentage(
                rawB,
                isStrict,
                'percentage',
                '<a:scrgbClr b>',
                errorCode,
                partPath,
            );
            const transforms = readColorTransforms(r, dmlNs, isStrict, errorCode, partPath);
            return { type: 'scrgbClr', r: rv, g: gv, b: bv, transforms };
        }
        case 'hslClr': {
            const rawHue = tag.attr('hue');
            const rawSat = tag.attr('sat');
            const rawLum = tag.attr('lum');
            if (rawHue === undefined || rawSat === undefined || rawLum === undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Missing required hue/sat/lum attribute on <a:hslClr> in ${partPath}`,
                    { path: partPath },
                );
            }
            const hue = parsePositiveFixedAngle(rawHue, '<a:hslClr hue>', errorCode, partPath);
            const sat = parsePercentage(
                rawSat,
                isStrict,
                'percentage',
                '<a:hslClr sat>',
                errorCode,
                partPath,
            );
            const lum = parsePercentage(
                rawLum,
                isStrict,
                'percentage',
                '<a:hslClr lum>',
                errorCode,
                partPath,
            );
            const transforms = readColorTransforms(r, dmlNs, isStrict, errorCode, partPath);
            return { type: 'hslClr', hue, sat, lum, transforms };
        }
        case 'sysClr': {
            const rawVal = tag.attr('val');
            if (rawVal === undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Missing required val attribute on <a:sysClr> in ${partPath}`,
                    { path: partPath },
                );
            }
            const trimmedVal = trimXmlWs(rawVal);
            if (!SYSTEM_COLOR_VALS.has(trimmedVal)) {
                throw new DrawingMlError(
                    errorCode,
                    `Invalid system color ${JSON.stringify(rawVal)} on <a:sysClr val> in ${partPath}`,
                    { path: partPath },
                );
            }
            const rawLastClr = tag.attr('lastClr');
            const lastClr =
                rawLastClr !== undefined
                    ? parseHexColorRgb(rawLastClr, '<a:sysClr lastClr>', errorCode, partPath)
                    : undefined;
            const transforms = readColorTransforms(r, dmlNs, isStrict, errorCode, partPath);
            return { type: 'sysClr', val: trimmedVal as SystemColorVal, lastClr, transforms };
        }
        case 'schemeClr': {
            const rawVal = tag.attr('val');
            if (rawVal === undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Missing required val attribute on <a:schemeClr> in ${partPath}`,
                    { path: partPath },
                );
            }
            const trimmedVal = trimXmlWs(rawVal);
            if (!SCHEME_COLOR_VALS.has(trimmedVal)) {
                throw new DrawingMlError(
                    errorCode,
                    `Invalid scheme color ${JSON.stringify(rawVal)} on <a:schemeClr val> in ${partPath}`,
                    { path: partPath },
                );
            }
            const transforms = readColorTransforms(r, dmlNs, isStrict, errorCode, partPath);
            return { type: 'schemeClr', val: trimmedVal as SchemeColorVal, transforms };
        }
        case 'prstClr': {
            const rawVal = tag.attr('val');
            if (rawVal === undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Missing required val attribute on <a:prstClr> in ${partPath}`,
                    { path: partPath },
                );
            }
            const trimmedVal = trimXmlWs(rawVal);
            if (!PRESET_COLOR_VALS.has(trimmedVal)) {
                throw new DrawingMlError(
                    errorCode,
                    `Invalid preset color ${JSON.stringify(rawVal)} on <a:prstClr val> in ${partPath}`,
                    { path: partPath },
                );
            }
            const transforms = readColorTransforms(r, dmlNs, isStrict, errorCode, partPath);
            return { type: 'prstClr', val: trimmedVal, transforms };
        }
        default:
            throw new DrawingMlError(
                errorCode,
                `Unexpected color element <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
    }
}

export function readColorTransforms(
    r: XmlReader,
    dmlNs: string,
    isStrict: boolean,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    containerNs = dmlNs,
): readonly DrawingColorTransform[] {
    const out: DrawingColorTransform[] = [];
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            if (child.namespace === containerNs) {
                throw new DrawingMlError(
                    errorCode,
                    `Unexpected <${child.name}> in color transforms in ${partPath}`,
                    { path: partPath },
                );
            }
            return;
        }
        if (NO_VAL_TRANSFORMS.has(child.name)) {
            out.push({ type: child.name as 'comp' | 'inv' | 'gray' | 'gamma' | 'invGamma' });
            return;
        }
        if (child.name === 'hue') {
            const rawVal = requireValAttr(child, '<a:hue>', errorCode, partPath);
            out.push({
                type: 'hue',
                val: parsePositiveFixedAngle(rawVal, '<a:hue val>', errorCode, partPath),
            });
            return;
        }
        if (child.name === 'hueOff') {
            const rawVal = requireValAttr(child, '<a:hueOff>', errorCode, partPath);
            out.push({
                type: 'hueOff',
                val: parseAngle(rawVal, '<a:hueOff val>', errorCode, partPath),
            });
            return;
        }
        const pctKind = PCT_TRANSFORM_KIND.get(child.name);
        if (pctKind !== undefined) {
            const rawVal = requireValAttr(child, `<a:${child.name}>`, errorCode, partPath);
            const val = parsePercentage(
                rawVal,
                isStrict,
                pctKind,
                `<a:${child.name} val>`,
                errorCode,
                partPath,
            );
            out.push({
                type: child.name as Exclude<
                    DrawingColorTransform['type'],
                    'comp' | 'inv' | 'gray' | 'gamma' | 'invGamma' | 'hue' | 'hueOff'
                >,
                val,
            });
            return;
        }
        throw new DrawingMlError(
            errorCode,
            `Unexpected color transform element <a:${child.name}> in ${partPath}`,
            { path: partPath },
        );
    });
    return out;
}

function requireValAttr(
    tag: XmlStartTag,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): string {
    const raw = tag.attr('val');
    if (raw === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required val attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return raw;
}
