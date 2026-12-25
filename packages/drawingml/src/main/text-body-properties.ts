import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { DRAWINGML_MAIN_STRICT_NS, matchesNamespace } from '../common/namespace.js';
import {
    MAX_SIGNED_INT,
    MIN_SIGNED_INT,
    parseAngle,
    parsePercentage,
    parseSignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { parseDrawingCoordinate } from './geometry.js';
import type { DrawingCoordinate } from './geometry.js';
import { type DrawingScene3D, readDrawingScene3D } from './scene3d.js';
import { type DrawingGeomGuide, ShapeGeometryReader } from './shape-geometry.js';
import { type DrawingShape3D, readDrawingShape3D } from './shape3d.js';

const TEXT_WARPS = [
    'textNoShape',
    'textPlain',
    'textStop',
    'textTriangle',
    'textTriangleInverted',
    'textChevron',
    'textChevronInverted',
    'textRingInside',
    'textRingOutside',
    'textArchUp',
    'textArchDown',
    'textCircle',
    'textButton',
    'textArchUpPour',
    'textArchDownPour',
    'textCirclePour',
    'textButtonPour',
    'textCurveUp',
    'textCurveDown',
    'textCanUp',
    'textCanDown',
    'textWave1',
    'textWave2',
    'textDoubleWave1',
    'textWave4',
    'textInflate',
    'textDeflate',
    'textInflateBottom',
    'textDeflateBottom',
    'textInflateTop',
    'textDeflateTop',
    'textDeflateInflate',
    'textDeflateInflateDeflate',
    'textFadeRight',
    'textFadeLeft',
    'textFadeUp',
    'textFadeDown',
    'textSlantUp',
    'textSlantDown',
    'textCascadeUp',
    'textCascadeDown',
] as const;

/** 预设文字变形（ECMA-376 Part 1 §20.1.9.19）。调整公式保留原文。 @public */
export interface DrawingPresetTextWarp {
    readonly prst: (typeof TEXT_WARPS)[number];
    readonly avLst: readonly DrawingGeomGuide[] | undefined;
}

/**
 * 文本框自动调整声明（`EG_TextAutofit`）。比例以千分之一百分点表示。
 * @public
 */
export type DrawingTextAutofit =
    | { readonly type: 'noAutofit' }
    | { readonly type: 'spAutoFit' }
    | {
          readonly type: 'normAutofit';
          readonly fontScale: number | undefined;
          readonly lnSpcReduction: number | undefined;
      };

/**
 * 文本框整体属性（`CT_TextBodyProperties`，ECMA-376 Part 1 §21.1.2.1.1）。
 * @public
 */
export interface DrawingTextBodyPr {
    readonly rot: number | undefined;
    readonly spcFirstLastPara: boolean | undefined;
    readonly vertOverflow: 'overflow' | 'ellipsis' | 'clip' | undefined;
    readonly horzOverflow: 'overflow' | 'clip' | undefined;
    readonly vert:
        | 'horz'
        | 'vert'
        | 'vert270'
        | 'wordArtVert'
        | 'eaVert'
        | 'mongolianVert'
        | 'wordArtVertRtl'
        | undefined;
    readonly wrap: 'none' | 'square' | undefined;
    readonly lIns: DrawingCoordinate | undefined;
    readonly tIns: DrawingCoordinate | undefined;
    readonly rIns: DrawingCoordinate | undefined;
    readonly bIns: DrawingCoordinate | undefined;
    readonly numCol: number | undefined;
    readonly spcCol: number | undefined;
    readonly rtlCol: boolean | undefined;
    readonly fromWordArt: boolean | undefined;
    readonly anchor: 't' | 'ctr' | 'b' | 'just' | 'dist' | undefined;
    readonly anchorCtr: boolean | undefined;
    readonly forceAA: boolean | undefined;
    readonly upright: boolean | undefined;
    readonly compatLnSpc: boolean | undefined;
    readonly prstTxWarp: DrawingPresetTextWarp | undefined;
    readonly autofit: DrawingTextAutofit | undefined;
    /** 文本框自身的场景，独立于形状的场景。 */
    readonly scene3d: DrawingScene3D | undefined;
    /** 三维文字属性，与 flatTx 互斥。 */
    readonly sp3d: DrawingShape3D | undefined;
    /** 平面文字声明，z 保留 EMU 整数或带单位的度量值。 */
    readonly flatTx: { readonly z: DrawingCoordinate | undefined } | undefined;
    readonly extLst: readonly DrawingExtension[];
}

const CHILD_ORDER = new Map<string, number>([
    ['prstTxWarp', 1],
    ['noAutofit', 2],
    ['normAutofit', 2],
    ['spAutoFit', 2],
    ['scene3d', 3],
    ['sp3d', 4],
    ['flatTx', 4],
    ['extLst', 5],
]);

/** 读取宿主或 DrawingML 文本体中的 CT_TextBodyProperties。 @public */
export function readBodyPr(
    r: XmlReader,
    tag: XmlStartTag,
    namespaces: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextBodyPr {
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in <a:bodyPr> in ${partPath}`, {
            path: partPath,
        });
    }
    function token<T extends string>(name: string, values: readonly T[]): T | undefined {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = trimXmlWs(raw);
        const choice = values.find((v) => v === value);
        if (choice === undefined) invalid(`Invalid ${name} ${JSON.stringify(raw)}`);
        return choice;
    }
    function bool(name: string): boolean | undefined {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseXmlBoolean(raw, `<a:bodyPr ${name}>`, errorCode, partPath);
    }
    function inset(name: string): DrawingCoordinate | undefined {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = parseDrawingCoordinate(raw, `<a:bodyPr ${name}>`, errorCode, partPath);
        if (typeof value === 'number' && (value < MIN_SIGNED_INT || value > MAX_SIGNED_INT)) {
            invalid(`Out-of-range ${name} ${JSON.stringify(raw)}`);
        }
        return value;
    }
    const rawRot = tag.attr('rot');
    const numCol = tag.attr('numCol');
    const spcCol = tag.attr('spcCol');
    let prstTxWarp: DrawingPresetTextWarp | undefined;
    let autofit: DrawingTextAutofit | undefined;
    let scene3d: DrawingScene3D | undefined;
    let sp3d: DrawingShape3D | undefined;
    let flatTx: DrawingTextBodyPr['flatTx'];
    let extLst: readonly DrawingExtension[] = [];
    let stage = 0;
    r.readChildren((child) => {
        const dmlNs = child.namespace;
        if (!matchesNamespace(dmlNs, namespaces)) return;
        const order = CHILD_ORDER.get(child.name);
        if (order === undefined || order <= stage) {
            invalid(`Unexpected or out-of-order <a:${child.name}>`);
        }
        stage = order;
        switch (child.name) {
            case 'prstTxWarp': {
                const raw = child.attr('prst') ?? invalid('Missing prst on <a:prstTxWarp>');
                const value = trimXmlWs(raw);
                const prst =
                    TEXT_WARPS.find((v) => v === value) ??
                    invalid(`Invalid <a:prstTxWarp prst> ${JSON.stringify(raw)}`);
                const geometry = new ShapeGeometryReader(r, dmlNs, errorCode, partPath);
                prstTxWarp = { prst, avLst: geometry.readAdjustments(child) };
                return;
            }
            case 'normAutofit':
            case 'spAutoFit':
            case 'noAutofit':
                autofit = readAutofit(r, child, child.name, dmlNs, errorCode, partPath);
                break;
            case 'scene3d':
                scene3d = readDrawingScene3D(r, dmlNs, errorCode, partPath);
                break;
            case 'sp3d':
                sp3d = readDrawingShape3D(r, child, dmlNs, errorCode, partPath);
                break;
            case 'flatTx':
                flatTx = readFlatText(r, child, dmlNs, errorCode, partPath);
                break;
            case 'extLst':
                extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
        }
    });
    return {
        rot:
            rawRot === undefined
                ? undefined
                : parseAngle(rawRot, '<a:bodyPr rot>', errorCode, partPath),
        spcFirstLastPara: bool('spcFirstLastPara'),
        vertOverflow: token('vertOverflow', ['overflow', 'ellipsis', 'clip']),
        horzOverflow: token('horzOverflow', ['overflow', 'clip']),
        vert: token('vert', [
            'horz',
            'vert',
            'vert270',
            'wordArtVert',
            'eaVert',
            'mongolianVert',
            'wordArtVertRtl',
        ]),
        wrap: token('wrap', ['none', 'square']),
        lIns: inset('lIns'),
        tIns: inset('tIns'),
        rIns: inset('rIns'),
        bIns: inset('bIns'),
        numCol:
            numCol === undefined
                ? undefined
                : parseSignedInt(numCol, '<a:bodyPr numCol>', errorCode, partPath, 1, 16),
        spcCol:
            spcCol === undefined
                ? undefined
                : parseSignedInt(spcCol, '<a:bodyPr spcCol>', errorCode, partPath, 0),
        rtlCol: bool('rtlCol'),
        fromWordArt: bool('fromWordArt'),
        anchor: token('anchor', ['t', 'ctr', 'b', 'just', 'dist']),
        anchorCtr: bool('anchorCtr'),
        forceAA: bool('forceAA'),
        upright: bool('upright'),
        compatLnSpc: bool('compatLnSpc'),
        prstTxWarp,
        autofit,
        scene3d,
        sp3d,
        flatTx,
        extLst,
    };
}

function readAutofit(
    r: XmlReader,
    tag: XmlStartTag,
    type: DrawingTextAutofit['type'],
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextAutofit {
    function percentage(name: string, min: number, max: number): number | undefined {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const context = `<a:normAutofit ${name}>`;
        // Transitional 的整数分支单独限值，两版的百分数字符串均使用 ST_Percentage。
        if (dmlNs !== DRAWINGML_MAIN_STRICT_NS && !raw.endsWith('%')) {
            return parseSignedInt(raw, context, errorCode, partPath, min, max);
        }
        return parsePercentage(
            raw,
            dmlNs === DRAWINGML_MAIN_STRICT_NS,
            'percentage',
            context,
            errorCode,
            partPath,
        );
    }
    r.readChildren((child) => {
        if (child.namespace === dmlNs) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:${type}> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    if (type !== 'normAutofit') return { type };
    return {
        type,
        fontScale: percentage('fontScale', 1000, 100000),
        lnSpcReduction: percentage('lnSpcReduction', 0, 13200000),
    };
}

/** 文字体与图示快速样式共用的 a:flatTx。 */
export function readFlatText(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    const raw = tag.attr('z');
    const z =
        raw === undefined
            ? undefined
            : parseDrawingCoordinate(raw, '<a:flatTx z>', errorCode, partPath);
    r.readChildren((nested) => {
        if (nested.namespace === dmlNs)
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${nested.name}> in <a:flatTx> in ${partPath}`,
                { path: partPath },
            );
    });
    return { z };
}
