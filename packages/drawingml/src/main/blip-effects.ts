import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { DRAWINGML_MAIN_STRICT_NS } from '../common/namespace.js';
import {
    parsePercentage,
    parsePositiveFixedAngle,
    parseXmlBoolean,
    trimXmlWs,
} from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readDrawingColor, readDrawingColorElement, readOptionalDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';
import { parsePositiveCoordinate } from './geometry.js';
import type { DrawingFill, readDrawingFill } from './shape-props.js';

/** 模糊（ECMA-376 Part 1 §20.1.8.15）。半径的单位为 EMU。 @public */
export interface DrawingBlur {
    readonly rad: number | undefined;
    readonly grow: boolean | undefined;
}

/** 填充叠加（ECMA-376 Part 1 §20.1.8.29）。 @public */
export interface DrawingFillOverlay {
    readonly blend: 'over' | 'mult' | 'screen' | 'darken' | 'lighten';
    readonly fill: DrawingFill;
}

/**
 * 图片引用上的单项效果（ECMA-376 Part 1 §20.1.8，CT_Blip）。
 * 百分比以千分之一百分点计，hue 以 1/60000 度计，rad 以 EMU 计。
 * @public
 */
export type DrawingBlipEffect =
    | { readonly type: 'alphaCeiling' | 'alphaFloor' | 'grayscl' }
    | { readonly type: 'alphaBiLevel' | 'biLevel'; readonly thresh: number }
    | { readonly type: 'alphaInv'; readonly color: DrawingColor | undefined }
    | {
          readonly type: 'alphaMod';
          /** 仅保留容器属性，容器内的效果通过宿主 Part 的 XML Tree 查看。 */
          readonly cont: {
              readonly type: 'sib' | 'tree' | undefined;
              readonly name: string | undefined;
          };
      }
    | { readonly type: 'alphaModFix'; readonly amt: number | undefined }
    | { readonly type: 'alphaRepl'; readonly a: number }
    | ({ readonly type: 'blur' } & DrawingBlur)
    | {
          readonly type: 'clrChange';
          readonly useA: boolean | undefined;
          readonly clrFrom: DrawingColor;
          readonly clrTo: DrawingColor;
      }
    | { readonly type: 'clrRepl'; readonly color: DrawingColor }
    | { readonly type: 'duotone'; readonly colors: readonly [DrawingColor, DrawingColor] }
    | ({ readonly type: 'fillOverlay' } & DrawingFillOverlay)
    | {
          readonly type: 'hsl';
          readonly hue: number | undefined;
          readonly sat: number | undefined;
          readonly lum: number | undefined;
      }
    | {
          readonly type: 'lum';
          readonly bright: number | undefined;
          readonly contrast: number | undefined;
      }
    | { readonly type: 'tint'; readonly hue: number | undefined; readonly amt: number | undefined };

export function readBlipEffect(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    readFill: typeof readDrawingFill,
): DrawingBlipEffect {
    const type = tag.name;
    const isStrict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} on <a:${type}> in ${partPath}`, {
            path: partPath,
        });
    }
    function fixed(name: string) {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parsePercentage(
                  raw,
                  isStrict,
                  'fixedPercentage',
                  `<a:${type} ${name}>`,
                  errorCode,
                  partPath,
              );
    }
    function requiredPositiveFixed(name: string) {
        const raw = tag.attr(name);
        if (raw === undefined) invalid(`Missing required ${name}`);
        return parsePercentage(
            raw,
            isStrict,
            'positiveFixedPercentage',
            `<a:${type} ${name}>`,
            errorCode,
            partPath,
        );
    }
    function bool(name: string) {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseXmlBoolean(raw, `<a:${type} ${name}>`, errorCode, partPath);
    }
    function hue() {
        const raw = tag.attr('hue');
        return raw === undefined
            ? undefined
            : parsePositiveFixedAngle(raw, `<a:${type} hue>`, errorCode, partPath);
    }
    function leaf(effect: DrawingBlipEffect) {
        r.readChildren((child) => {
            if (child.namespace === dmlNs) invalid(`Unexpected child <a:${child.name}>`);
        });
        return effect;
    }
    function singleChild<T>(read: (child: XmlStartTag) => T): T {
        let value: T | undefined;
        r.readChildren((child) => {
            if (child.namespace !== dmlNs) return;
            if (value !== undefined) invalid(`Unexpected child <a:${child.name}>`);
            value = read(child);
        });
        if (value === undefined) invalid('Missing required child');
        return value;
    }
    switch (type) {
        case 'alphaCeiling':
        case 'alphaFloor':
        case 'grayscl':
            return leaf({ type });
        case 'alphaBiLevel':
        case 'biLevel':
            return leaf({ type, thresh: requiredPositiveFixed('thresh') });
        case 'alphaRepl':
            return leaf({ type, a: requiredPositiveFixed('a') });
        case 'alphaModFix': {
            const amt = tag.attr('amt');
            return leaf({
                type,
                amt:
                    amt === undefined
                        ? undefined
                        : parsePercentage(
                              amt,
                              isStrict,
                              'positivePercentage',
                              '<a:alphaModFix amt>',
                              errorCode,
                              partPath,
                          ),
            });
        }
        case 'lum':
            return leaf({ type, bright: fixed('bright'), contrast: fixed('contrast') });
        case 'hsl':
            return leaf({ type, hue: hue(), sat: fixed('sat'), lum: fixed('lum') });
        case 'tint':
            return leaf({ type, hue: hue(), amt: fixed('amt') });
        case 'blur': {
            const rad = tag.attr('rad');
            return leaf({
                type,
                rad:
                    rad === undefined
                        ? undefined
                        : parsePositiveCoordinate(rad, '<a:blur rad>', errorCode, partPath),
                grow: bool('grow'),
            });
        }
        case 'alphaInv':
            return {
                type,
                color: readOptionalDrawingColor(r, dmlNs, 'a:alphaInv', errorCode, partPath),
            };
        case 'clrRepl':
            return { type, color: readDrawingColor(r, dmlNs, 'a:clrRepl', errorCode, partPath) };
        case 'clrChange': {
            const useA = bool('useA');
            let clrFrom: DrawingColor | undefined;
            let clrTo: DrawingColor | undefined;
            r.readChildren((child) => {
                if (child.namespace !== dmlNs) return;
                const expected = clrFrom === undefined ? 'clrFrom' : 'clrTo';
                if (clrTo !== undefined || child.name !== expected) {
                    invalid(`Unexpected or out-of-order <a:${child.name}>`);
                }
                const color = readDrawingColor(r, dmlNs, `a:${expected}`, errorCode, partPath);
                if (expected === 'clrFrom') clrFrom = color;
                else clrTo = color;
            });
            if (clrFrom === undefined || clrTo === undefined) {
                invalid('Expected clrFrom followed by clrTo');
            }
            return { type, useA, clrFrom, clrTo };
        }
        case 'duotone': {
            const colors: DrawingColor[] = [];
            r.readChildren((child) => {
                if (child.namespace !== dmlNs) return;
                if (colors.length === 2) invalid('Expected two colors');
                colors.push(readDrawingColorElement(r, child, dmlNs, errorCode, partPath));
            });
            const [first, second] = colors;
            if (first === undefined || second === undefined) invalid('Expected two colors');
            return { type, colors: [first, second] };
        }
        case 'alphaMod': {
            const cont = singleChild((child) => {
                if (child.name !== 'cont') invalid('Expected a:cont');
                const raw = child.attr('type');
                const mode = raw === undefined ? undefined : trimXmlWs(raw);
                if (mode !== undefined && mode !== 'tree' && mode !== 'sib') {
                    invalid('Invalid a:cont type');
                }
                return { type: mode, name: child.attr('name') } as const;
            });
            return { type, cont };
        }
        case 'fillOverlay': {
            const blend = trimXmlWs(tag.attr('blend') ?? '');
            if (
                blend !== 'over' &&
                blend !== 'mult' &&
                blend !== 'screen' &&
                blend !== 'darken' &&
                blend !== 'lighten'
            ) {
                invalid('Missing or invalid blend');
            }
            const fill = singleChild((child) => readFill(r, child, dmlNs, errorCode, partPath));
            return { type, blend, fill };
        }
        default:
            invalid('Unexpected picture effect');
    }
}
