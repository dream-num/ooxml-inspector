import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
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
import { readDrawingColor } from './color.js';
import { UNIVERSAL_MEASURE_PATTERN } from './geometry.js';
import { isDrawingFillTag, readDrawingFill } from './shape-props.js';
import type { DrawingFill } from './shape-props.js';
import { readAutoNumber, readBulletBlip, readBulletPercent } from './text-bullet.js';
import type {
    DrawingTextBullet,
    DrawingTextBulletColor,
    DrawingTextBulletFont,
    DrawingTextBulletSize,
} from './text-bullet.js';
import { readTextFontAttributes } from './text-font.js';
import type { DrawingTextFont } from './text-font.js';

/**
 * 文本字符样式（`CT_TextCharacterProperties` / `<a:defRPr>` / `<a:rPr>` / `<a:endParaRPr>`）。
 * @public
 */
export interface DrawingTextRunPr {
    readonly lang: string | undefined;
    readonly altLang: string | undefined;
    readonly sz: number | undefined;
    readonly b: boolean | undefined;
    readonly i: boolean | undefined;
    readonly u:
        | 'none'
        | 'words'
        | 'sng'
        | 'dbl'
        | 'heavy'
        | 'dotted'
        | 'dottedHeavy'
        | 'dash'
        | 'dashHeavy'
        | 'dashLong'
        | 'dashLongHeavy'
        | 'dotDash'
        | 'dotDashHeavy'
        | 'dotDotDash'
        | 'dotDotDashHeavy'
        | 'wavy'
        | 'wavyHeavy'
        | 'wavyDbl'
        | undefined;
    readonly strike: 'noStrike' | 'sngStrike' | 'dblStrike' | undefined;
    /** 启用字距调整的最小字号，单位为百分之一磅。 */
    readonly kern: number | undefined;
    /** 字符间距，保留百分之一磅整数或带单位的度量值。 */
    readonly spc: number | string | undefined;
    readonly baseline: number | undefined;
    readonly fill: DrawingFill | undefined;
    readonly latin: DrawingTextFont | undefined;
    readonly ea: DrawingTextFont | undefined;
    readonly cs: DrawingTextFont | undefined;
    readonly sym: DrawingTextFont | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 段落内文本片断（`<a:r>` / `<a:br>` / `<a:fld>`）。
 * @public
 */
export type DrawingTextRun =
    | {
          readonly type: 'r';
          readonly rPr: DrawingTextRunPr | undefined;
          readonly t: string;
      }
    | {
          readonly type: 'br';
          readonly rPr: DrawingTextRunPr | undefined;
      }
    | {
          readonly type: 'fld';
          readonly id: string;
          readonly fieldType: string | undefined;
          readonly pPr: DrawingTextParagraphPr | undefined;
          readonly rPr: DrawingTextRunPr | undefined;
          readonly t: string | undefined;
      };

/**
 * 段落属性（`CT_TextParagraphProperties` / `<a:pPr>`）。
 * @public
 */
export interface DrawingTextParagraphPr {
    readonly algn: 'l' | 'ctr' | 'r' | 'just' | 'justLow' | 'dist' | 'thaiDist' | undefined;
    readonly lvl: number | undefined;
    readonly rtl: boolean | undefined;
    readonly bulletColor: DrawingTextBulletColor | undefined;
    readonly bulletSize: DrawingTextBulletSize | undefined;
    readonly bulletFont: DrawingTextBulletFont | undefined;
    readonly bullet: DrawingTextBullet | undefined;
    readonly defRPr: DrawingTextRunPr | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 文本框单个段落（`<a:p>`，`CT_TextParagraph`）。
 * @public
 */
export interface DrawingTextParagraph {
    readonly pPr: DrawingTextParagraphPr | undefined;
    readonly runs: readonly DrawingTextRun[];
    readonly endParaRPr: DrawingTextRunPr | undefined;
}

/**
 * 文本框整体属性（`<a:bodyPr>`，`CT_TextBodyProperties`）。
 * @public
 */
export interface DrawingTextBodyPr {
    readonly rot: number | undefined;
    readonly vert: string | undefined;
    readonly wrap: 'none' | 'square' | undefined;
    readonly anchor: 't' | 'ctr' | 'b' | 'just' | 'dist' | undefined;
    readonly anchorCtr: boolean | undefined;
    readonly rtlCol: boolean | undefined;
}

/**
 * 列表默认段落属性与各级独立声明（`a:lstStyle`，`CT_TextListStyle`）。
 * @public
 */
export interface DrawingTextListStyle {
    readonly defPPr: DrawingTextParagraphPr | undefined;
    readonly lvl1pPr: DrawingTextParagraphPr | undefined;
    readonly lvl2pPr: DrawingTextParagraphPr | undefined;
    readonly lvl3pPr: DrawingTextParagraphPr | undefined;
    readonly lvl4pPr: DrawingTextParagraphPr | undefined;
    readonly lvl5pPr: DrawingTextParagraphPr | undefined;
    readonly lvl6pPr: DrawingTextParagraphPr | undefined;
    readonly lvl7pPr: DrawingTextParagraphPr | undefined;
    readonly lvl8pPr: DrawingTextParagraphPr | undefined;
    readonly lvl9pPr: DrawingTextParagraphPr | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * DrawingML 文本框主体（`CT_TextBody`，支持 `xdr:txBody`、`c:rich`、`c:txPr`、`a:txBody`）。
 * @public
 */
export interface DrawingTextBody {
    readonly bodyPr: DrawingTextBodyPr;
    readonly lstStyle: DrawingTextListStyle | undefined;
    readonly paragraphs: readonly DrawingTextParagraph[];
}

const PARA_ALGNS = new Set<string>(['l', 'ctr', 'r', 'just', 'justLow', 'dist', 'thaiDist']);
const UNDERLINE_TYPES = [
    'none',
    'words',
    'sng',
    'dbl',
    'heavy',
    'dotted',
    'dottedHeavy',
    'dash',
    'dashHeavy',
    'dashLong',
    'dashLongHeavy',
    'dotDash',
    'dotDashHeavy',
    'dotDotDash',
    'dotDotDashHeavy',
    'wavy',
    'wavyHeavy',
    'wavyDbl',
] as const;
const STRIKE_TYPES = new Set<string>(['noStrike', 'sngStrike', 'dblStrike']);
const WRAP_TYPES = new Set<string>(['none', 'square']);
const ANCHOR_TYPES = new Set<string>(['t', 'ctr', 'b', 'just', 'dist']);

/**
 * 流式读取 `CT_TextBody` 元素（不限定宿主元素名）。
 * @public
 */
export function readDrawingTextBody(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextBody {
    let bodyPr: DrawingTextBodyPr | undefined;
    let lstStyle: DrawingTextListStyle | undefined;
    const paragraphs: DrawingTextParagraph[] = [];
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        switch (child.name) {
            case 'bodyPr':
                if (stage !== 0) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected or duplicate <a:bodyPr> in textBody in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                bodyPr = readBodyPr(child, errorCode, partPath);
                return;
            case 'lstStyle':
                if (stage !== 1) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected or duplicate <a:lstStyle> in textBody in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                lstStyle = readListStyle(r, child, dmlNs, errorCode, partPath);
                return;
            case 'p':
                if (stage === 0) {
                    throw new DrawingMlError(
                        errorCode,
                        `<a:p> cannot appear before <a:bodyPr> in textBody in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                paragraphs.push(readParagraph(r, dmlNs, errorCode, partPath));
                return;
            default:
                throw new DrawingMlError(
                    errorCode,
                    `Unexpected element <a:${child.name}> in textBody in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    if (bodyPr === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required <a:bodyPr> in textBody in ${partPath}`,
            { path: partPath },
        );
    }
    if (paragraphs.length === 0) {
        throw new DrawingMlError(
            errorCode,
            `textBody requires at least one <a:p> paragraph in ${partPath}`,
            { path: partPath },
        );
    }

    return { bodyPr, lstStyle, paragraphs };
}

/**
 * 将 {@link DrawingTextBody} 拼接为纯文本（段落与 `<a:br>` 以 `'\n'` 分隔）。
 * @public
 */
export function drawingTextBodyToPlainText(body: DrawingTextBody): string {
    return body.paragraphs
        .map((p) =>
            p.runs
                .map((run) => {
                    if (run.type === 'br') return '\n';
                    return run.t ?? '';
                })
                .join(''),
        )
        .join('\n');
}

function readBodyPr(
    tag: XmlStartTag,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextBodyPr {
    const rawRot = tag.attr('rot');
    const rot =
        rawRot !== undefined
            ? parseAngle(rawRot, '<a:bodyPr rot>', errorCode, partPath)
            : undefined;
    const rawVert = tag.attr('vert');
    const vert = rawVert !== undefined ? trimXmlWs(rawVert) : undefined;

    const rawWrap = tag.attr('wrap');
    let wrap: DrawingTextBodyPr['wrap'];
    if (rawWrap !== undefined) {
        const t = trimXmlWs(rawWrap);
        if (!WRAP_TYPES.has(t)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid wrap ${JSON.stringify(rawWrap)} on <a:bodyPr> in ${partPath}`,
                { path: partPath },
            );
        }
        wrap = t as DrawingTextBodyPr['wrap'];
    }

    const rawAnchor = tag.attr('anchor');
    let anchor: DrawingTextBodyPr['anchor'];
    if (rawAnchor !== undefined) {
        const t = trimXmlWs(rawAnchor);
        if (!ANCHOR_TYPES.has(t)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid anchor ${JSON.stringify(rawAnchor)} on <a:bodyPr> in ${partPath}`,
                { path: partPath },
            );
        }
        anchor = t as DrawingTextBodyPr['anchor'];
    }

    const rawAnchorCtr = tag.attr('anchorCtr');
    const anchorCtr =
        rawAnchorCtr !== undefined
            ? parseXmlBoolean(rawAnchorCtr, '<a:bodyPr anchorCtr>', errorCode, partPath)
            : undefined;
    const rawRtlCol = tag.attr('rtlCol');
    const rtlCol =
        rawRtlCol !== undefined
            ? parseXmlBoolean(rawRtlCol, '<a:bodyPr rtlCol>', errorCode, partPath)
            : undefined;

    return { rot, vert, wrap, anchor, anchorCtr, rtlCol };
}

function readParagraph(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextParagraph {
    let pPr: DrawingTextParagraphPr | undefined;
    const runs: DrawingTextRun[] = [];
    let endParaRPr: DrawingTextRunPr | undefined;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (
            endParaRPr !== undefined ||
            (child.name === 'pPr' && (pPr !== undefined || runs.length > 0))
        ) {
            throw new DrawingMlError(
                errorCode,
                `Duplicate or out-of-order <a:${child.name}> in <a:p> in ${partPath}`,
                { path: partPath },
            );
        }
        switch (child.name) {
            case 'pPr':
                pPr = readParagraphPr(r, child, dmlNs, errorCode, partPath);
                return;
            case 'r':
                runs.push(readRegularRun(r, dmlNs, errorCode, partPath));
                return;
            case 'br':
                runs.push(readLineBreak(r, dmlNs, errorCode, partPath));
                return;
            case 'fld':
                runs.push(readFieldRun(r, child, dmlNs, errorCode, partPath));
                return;
            case 'endParaRPr':
                endParaRPr = readRunPr(r, child, dmlNs, errorCode, partPath);
                return;
            default:
                throw new DrawingMlError(
                    errorCode,
                    `Unexpected <a:${child.name}> in <a:p> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    return { pPr, runs, endParaRPr };
}

// 同一组内的元素互斥，每组只能出现一次。
const LIST_STYLE_CHILDREN = [
    ['defPPr'],
    ['lvl1pPr'],
    ['lvl2pPr'],
    ['lvl3pPr'],
    ['lvl4pPr'],
    ['lvl5pPr'],
    ['lvl6pPr'],
    ['lvl7pPr'],
    ['lvl8pPr'],
    ['lvl9pPr'],
    ['extLst'],
];
const PARAGRAPH_CHILDREN = [
    ['lnSpc'],
    ['spcBef'],
    ['spcAft'],
    ['buClrTx', 'buClr'],
    ['buSzTx', 'buSzPct', 'buSzPts'],
    ['buFontTx', 'buFont'],
    ['buNone', 'buAutoNum', 'buChar', 'buBlip'],
    ['tabLst'],
    ['defRPr'],
    ['extLst'],
];
const RUN_CHILDREN = [
    ['ln'],
    ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'],
    ['effectLst', 'effectDag'],
    ['highlight'],
    ['uLnTx', 'uLn'],
    ['uFillTx', 'uFill'],
    ['latin'],
    ['ea'],
    ['cs'],
    ['sym'],
    ['hlinkClick'],
    ['hlinkMouseOver'],
    ['rtl'],
    ['extLst'],
];

function readPropertyChildren(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    order: readonly (readonly string[])[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
    visit: (child: XmlStartTag) => void,
): void {
    let last = -1;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        const index = order.findIndex((group) => group.includes(child.name));
        if (index <= last) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected or out-of-order <a:${child.name}> in <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        last = index;
        visit(child);
    });
}

function assertNoDrawingChildren(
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

function readListStyle(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextListStyle {
    const properties: Record<string, DrawingTextParagraphPr> = {};
    let extLst: readonly DrawingExtension[] = [];
    readPropertyChildren(r, tag, dmlNs, LIST_STYLE_CHILDREN, errorCode, partPath, (child) => {
        if (child.name === 'extLst') {
            extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
        } else {
            properties[child.name] = readParagraphPr(r, child, dmlNs, errorCode, partPath);
        }
    });
    return {
        defPPr: properties.defPPr,
        lvl1pPr: properties.lvl1pPr,
        lvl2pPr: properties.lvl2pPr,
        lvl3pPr: properties.lvl3pPr,
        lvl4pPr: properties.lvl4pPr,
        lvl5pPr: properties.lvl5pPr,
        lvl6pPr: properties.lvl6pPr,
        lvl7pPr: properties.lvl7pPr,
        lvl8pPr: properties.lvl8pPr,
        lvl9pPr: properties.lvl9pPr,
        extLst,
    };
}

function readParagraphPr(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextParagraphPr {
    const rawAlgn = tag.attr('algn');
    let algn: DrawingTextParagraphPr['algn'];
    if (rawAlgn !== undefined) {
        const t = trimXmlWs(rawAlgn);
        if (!PARA_ALGNS.has(t)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid algn ${JSON.stringify(rawAlgn)} on <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        algn = t as DrawingTextParagraphPr['algn'];
    }
    const rawLvl = tag.attr('lvl');
    const lvl =
        rawLvl !== undefined
            ? parseSignedInt(rawLvl, `<a:${tag.name} lvl>`, errorCode, partPath, 0, 8)
            : undefined;
    const rawRtl = tag.attr('rtl');
    const rtl =
        rawRtl !== undefined
            ? parseXmlBoolean(rawRtl, `<a:${tag.name} rtl>`, errorCode, partPath)
            : undefined;
    let bulletColor: DrawingTextBulletColor | undefined;
    let bulletSize: DrawingTextBulletSize | undefined;
    let bulletFont: DrawingTextBulletFont | undefined;
    let bullet: DrawingTextBullet | undefined;
    let defRPr: DrawingTextRunPr | undefined;
    let extLst: readonly DrawingExtension[] = [];
    readPropertyChildren(r, tag, dmlNs, PARAGRAPH_CHILDREN, errorCode, partPath, (child) => {
        switch (child.name) {
            case 'buClr':
                bulletColor = {
                    type: 'buClr',
                    color: readDrawingColor(r, dmlNs, 'a:buClr', errorCode, partPath),
                };
                return;
            case 'buBlip':
                bullet = { type: 'buBlip', blip: readBulletBlip(r, dmlNs, errorCode, partPath) };
                return;
            case 'defRPr':
                defRPr = readRunPr(r, child, dmlNs, errorCode, partPath);
                return;
            case 'extLst':
                extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
                return;
            case 'buClrTx':
                bulletColor = { type: 'buClrTx' };
                break;
            case 'buSzTx':
                bulletSize = { type: 'buSzTx' };
                break;
            case 'buSzPct':
            case 'buSzPts': {
                const raw = child.attr('val');
                if (raw === undefined)
                    throw new DrawingMlError(
                        errorCode,
                        `Missing val on <a:${child.name}> in ${partPath}`,
                        { path: partPath },
                    );
                const val =
                    child.name === 'buSzPct'
                        ? readBulletPercent(raw, dmlNs, errorCode, partPath)
                        : parseSignedInt(raw, '<a:buSzPts val>', errorCode, partPath, 100, 400000);
                bulletSize = { type: child.name, val };
                break;
            }
            case 'buFontTx':
                bulletFont = { type: 'buFontTx' };
                break;
            case 'buFont':
                bulletFont = {
                    type: 'buFont',
                    font: readTextFontAttributes(child, errorCode, partPath),
                };
                break;
            case 'buNone':
                bullet = { type: 'buNone' };
                break;
            case 'buChar': {
                const char = child.attr('char');
                if (char === undefined)
                    throw new DrawingMlError(
                        errorCode,
                        `Missing char on <a:buChar> in ${partPath}`,
                        { path: partPath },
                    );
                bullet = { type: 'buChar', char };
                break;
            }
            case 'buAutoNum':
                bullet = readAutoNumber(child, errorCode, partPath);
                break;
            default:
                return;
        }
        assertNoDrawingChildren(r, child, dmlNs, errorCode, partPath);
    });
    return { algn, lvl, rtl, bulletColor, bulletSize, bulletFont, bullet, defRPr, extLst };
}

const GUID_PATTERN = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

function readRegularRun(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextRun {
    let rPr: DrawingTextRunPr | undefined;
    let t: string | undefined;
    // CT_RegularTextRun 顺序：1=rPr?, 2=t (required, once)
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name === 'rPr') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:rPr> in <a:r> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            rPr = readRunPr(r, child, dmlNs, errorCode, partPath);
        } else if (child.name === 't') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate <a:t> element in <a:r> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            t = r.readText();
        }
    });

    if (t === undefined) {
        throw new DrawingMlError(errorCode, `<a:r> requires a <a:t> text element in ${partPath}`, {
            path: partPath,
        });
    }
    return { type: 'r', rPr, t };
}

function readLineBreak(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextRun {
    let rPr: DrawingTextRunPr | undefined;
    r.readChildren((child) => {
        if (child.namespace === dmlNs && child.name === 'rPr') {
            if (rPr !== undefined) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate <a:rPr> element in <a:br> in ${partPath}`,
                    { path: partPath },
                );
            }
            rPr = readRunPr(r, child, dmlNs, errorCode, partPath);
        }
    });
    return { type: 'br', rPr };
}

function readFieldRun(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextRun {
    const rawId = tag.attr('id');
    if (rawId === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required id attribute on <a:fld> in ${partPath}`,
            { path: partPath },
        );
    }
    const id = trimXmlWs(rawId);
    if (!GUID_PATTERN.test(id)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid GUID id ${JSON.stringify(rawId)} on <a:fld> in ${partPath}`,
            { path: partPath },
        );
    }
    const fieldType = tag.attr('type');
    let pPr: DrawingTextParagraphPr | undefined;
    let rPr: DrawingTextRunPr | undefined;
    let t: string | undefined;
    // CT_TextField 顺序：1=rPr?, 2=pPr?, 3=t?
    let stage = 0;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name === 'rPr') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:rPr> in <a:fld> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            rPr = readRunPr(r, child, dmlNs, errorCode, partPath);
        } else if (child.name === 'pPr') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    errorCode,
                    `Duplicate or out-of-order <a:pPr> in <a:fld> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 2;
            pPr = readParagraphPr(r, child, dmlNs, errorCode, partPath);
        } else if (child.name === 't') {
            if (stage >= 3) {
                throw new DrawingMlError(errorCode, `Duplicate <a:t> in <a:fld> in ${partPath}`, {
                    path: partPath,
                });
            }
            stage = 3;
            t = r.readText();
        }
    });
    return { type: 'fld', id, fieldType, rPr, pPr, t };
}

function readRunPr(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextRunPr {
    const isStrict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
    const rawSz = tag.attr('sz');
    const sz =
        rawSz !== undefined
            ? parseSignedInt(rawSz, `<a:${tag.name} sz>`, errorCode, partPath, 100, 400000)
            : undefined;
    const rawB = tag.attr('b');
    const b =
        rawB !== undefined
            ? parseXmlBoolean(rawB, `<a:${tag.name} b>`, errorCode, partPath)
            : undefined;
    const rawI = tag.attr('i');
    const i =
        rawI !== undefined
            ? parseXmlBoolean(rawI, `<a:${tag.name} i>`, errorCode, partPath)
            : undefined;
    const rawU = tag.attr('u');
    const token = rawU !== undefined ? trimXmlWs(rawU) : undefined;
    const u = token === undefined ? undefined : UNDERLINE_TYPES.find((item) => item === token);
    if (rawU !== undefined && u === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Invalid underline ${JSON.stringify(rawU)} on <a:${tag.name} u> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawStrike = tag.attr('strike');
    let strike: DrawingTextRunPr['strike'];
    if (rawStrike !== undefined) {
        const s = trimXmlWs(rawStrike);
        if (!STRIKE_TYPES.has(s)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid strike ${JSON.stringify(rawStrike)} on <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        strike = s as DrawingTextRunPr['strike'];
    }

    const rawKern = tag.attr('kern');
    const kern =
        rawKern === undefined
            ? undefined
            : parseSignedInt(rawKern, `<a:${tag.name} kern>`, errorCode, partPath, 0, 400000);
    const rawSpc = tag.attr('spc');
    const spc =
        rawSpc === undefined || UNIVERSAL_MEASURE_PATTERN.test(rawSpc)
            ? rawSpc
            : parseSignedInt(rawSpc, `<a:${tag.name} spc>`, errorCode, partPath, -400000, 400000);

    const rawBaseline = tag.attr('baseline');
    const baseline =
        rawBaseline !== undefined
            ? parsePercentage(
                  rawBaseline,
                  isStrict,
                  'percentage',
                  `<a:${tag.name} baseline>`,
                  errorCode,
                  partPath,
              )
            : undefined;

    let fill: DrawingFill | undefined;
    const fonts: Partial<Record<'latin' | 'ea' | 'cs' | 'sym', DrawingTextFont>> = {};
    let extLst: readonly DrawingExtension[] = [];

    readPropertyChildren(r, tag, dmlNs, RUN_CHILDREN, errorCode, partPath, (child) => {
        if (isDrawingFillTag(child, dmlNs)) {
            fill = readDrawingFill(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (
            child.name === 'latin' ||
            child.name === 'ea' ||
            child.name === 'cs' ||
            child.name === 'sym'
        ) {
            fonts[child.name] = readTextFontAttributes(child, errorCode, partPath);
            assertNoDrawingChildren(r, child, dmlNs, errorCode, partPath);
        } else if (child.name === 'extLst') {
            extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
        }
    });

    return {
        lang: tag.attr('lang'),
        altLang: tag.attr('altLang'),
        sz,
        b,
        i,
        u,
        strike,
        kern,
        spc,
        baseline,
        fill,
        latin: fonts.latin,
        ea: fonts.ea,
        cs: fonts.cs,
        sym: fonts.sym,
        extLst,
    };
}
