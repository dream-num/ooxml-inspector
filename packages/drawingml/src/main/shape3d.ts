import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { type DrawingExtension, readDrawingExtLst } from '../common/ext-lst.js';
import { DrawingMlError, type DrawingMlErrorCode } from '../errors.js';
import { type DrawingColor, readDrawingColor } from './color.js';
import {
    type DrawingCoordinate,
    parseDrawingCoordinate,
    parsePositiveCoordinate,
} from './geometry.js';
import { readToken } from './tokens.js';

const MATERIALS = [
    'legacyMatte',
    'legacyPlastic',
    'legacyMetal',
    'legacyWireframe',
    'matte',
    'plastic',
    'metal',
    'warmMatte',
    'translucentPowder',
    'powder',
    'dkEdge',
    'softEdge',
    'clear',
    'flat',
    'softmetal',
] as const;
const BEVELS = [
    'relaxedInset',
    'circle',
    'slope',
    'cross',
    'angle',
    'softRound',
    'convex',
    'coolSlant',
    'divot',
    'riblet',
    'hardEdge',
    'artDeco',
] as const;
const ORDER = ['bevelT', 'bevelB', 'extrusionClr', 'contourClr', 'extLst'];

/**
 * 形状顶部或底部斜面（`a:bevelT`、`a:bevelB`）。宽、高均以 EMU 表示。
 * @public
 */
export interface DrawingBevel {
    readonly w: number | undefined;
    readonly h: number | undefined;
    readonly prst: (typeof BEVELS)[number] | undefined;
}

/**
 * 三维形状属性（`a:sp3d`，ECMA-376 Part 1 §20.1.5.12）。
 * `z` 保留 EMU 整数或带单位的度量值，拉伸高度和轮廓宽度均以 EMU 表示。
 * @public
 */
export interface DrawingShape3D {
    readonly z: DrawingCoordinate | undefined;
    readonly extrusionH: number | undefined;
    readonly contourW: number | undefined;
    readonly prstMaterial: (typeof MATERIALS)[number] | undefined;
    readonly bevelT: DrawingBevel | undefined;
    readonly bevelB: DrawingBevel | undefined;
    readonly extrusionClr: DrawingColor | undefined;
    readonly contourClr: DrawingColor | undefined;
    readonly extLst: readonly DrawingExtension[];
}

export function readDrawingShape3D(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingShape3D {
    function size(element: XmlStartTag, name: string): number | undefined {
        const raw = element.attr(name);
        return raw === undefined
            ? undefined
            : parsePositiveCoordinate(raw, `<a:${element.name} ${name}>`, errorCode, partPath);
    }
    const rawZ = tag.attr('z');
    const z =
        rawZ === undefined
            ? undefined
            : parseDrawingCoordinate(rawZ, '<a:sp3d z>', errorCode, partPath);
    const extrusionH = size(tag, 'extrusionH');
    const contourW = size(tag, 'contourW');
    const prstMaterial = readToken(tag, 'prstMaterial', MATERIALS, errorCode, partPath);
    let bevelT: DrawingBevel | undefined;
    let bevelB: DrawingBevel | undefined;
    let extrusionClr: DrawingColor | undefined;
    let contourClr: DrawingColor | undefined;
    let extLst: readonly DrawingExtension[] = [];
    let previous = -1;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        const index = ORDER.indexOf(child.name);
        if (index <= previous)
            throw new DrawingMlError(
                errorCode,
                `Unexpected, duplicate or out-of-order <a:${child.name}> in <a:sp3d> in ${partPath}`,
                { path: partPath },
            );
        previous = index;
        switch (child.name) {
            case 'bevelT':
            case 'bevelB': {
                const bevel = {
                    w: size(child, 'w'),
                    h: size(child, 'h'),
                    prst: readToken(child, 'prst', BEVELS, errorCode, partPath),
                };
                if (child.name === 'bevelT') bevelT = bevel;
                else bevelB = bevel;
                r.readChildren((sub) => {
                    if (sub.namespace === dmlNs)
                        throw new DrawingMlError(
                            errorCode,
                            `Unexpected <a:${sub.name}> in <a:${child.name}> in ${partPath}`,
                            { path: partPath },
                        );
                });
                break;
            }
            case 'extrusionClr':
                extrusionClr = readDrawingColor(r, dmlNs, 'a:extrusionClr', errorCode, partPath);
                break;
            case 'contourClr':
                contourClr = readDrawingColor(r, dmlNs, 'a:contourClr', errorCode, partPath);
                break;
            case 'extLst':
                extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
                break;
        }
    });
    return {
        z,
        extrusionH,
        contourW,
        prstMaterial,
        bevelT,
        bevelB,
        extrusionClr,
        contourClr,
        extLst,
    };
}
