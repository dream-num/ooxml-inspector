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
import { isDrawingFillTag, readDrawingFill } from './shape-props.js';
import type { DrawingFill } from './shape-props.js';

/**
 * 文本字符样式（`CT_TextCharacterProperties` / `<a:rPr>` / `<a:endParaRPr>`）。
 * @public
 */
export interface DrawingTextRunPr {
    readonly lang: string | undefined;
    readonly altLang: string | undefined;
    readonly sz: number | undefined;
    readonly b: boolean | undefined;
    readonly i: boolean | undefined;
    readonly u: string | undefined;
    readonly strike: 'noStrike' | 'sngStrike' | 'dblStrike' | undefined;
    readonly baseline: number | undefined;
    readonly fill: DrawingFill | undefined;
    readonly latin: string | undefined;
    readonly ea: string | undefined;
    readonly cs: string | undefined;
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
 * DrawingML 文本框主体（`CT_TextBody`，支持 `xdr:txBody`、`c:txPr`、`a:txBody`）。
 * @public
 */
export interface DrawingTextBody {
    readonly bodyPr: DrawingTextBodyPr;
    readonly paragraphs: readonly DrawingTextParagraph[];
}

const PARA_ALGNS = new Set<string>(['l', 'ctr', 'r', 'just', 'justLow', 'dist', 'thaiDist']);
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
                if (stage > 1) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected or duplicate <a:lstStyle> in textBody in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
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

    return { bodyPr, paragraphs };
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

export function readBodyPr(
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
        switch (child.name) {
            case 'pPr':
                pPr = readParagraphPr(child, errorCode, partPath);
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
        }
    });

    return { pPr, runs, endParaRPr };
}

function readParagraphPr(
    tag: XmlStartTag,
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
                `Invalid algn ${JSON.stringify(rawAlgn)} on <a:pPr> in ${partPath}`,
                { path: partPath },
            );
        }
        algn = t as DrawingTextParagraphPr['algn'];
    }
    const rawLvl = tag.attr('lvl');
    const lvl =
        rawLvl !== undefined
            ? parseSignedInt(rawLvl, '<a:pPr lvl>', errorCode, partPath, 0, 8)
            : undefined;
    const rawRtl = tag.attr('rtl');
    const rtl =
        rawRtl !== undefined
            ? parseXmlBoolean(rawRtl, '<a:pPr rtl>', errorCode, partPath)
            : undefined;
    return { algn, lvl, rtl };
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
    return { type: 'fld', id, fieldType, rPr, t };
}

export function readRunPr(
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
            ? parseSignedInt(rawSz, '<a:rPr sz>', errorCode, partPath, 100, 400000)
            : undefined;
    const rawB = tag.attr('b');
    const b =
        rawB !== undefined ? parseXmlBoolean(rawB, '<a:rPr b>', errorCode, partPath) : undefined;
    const rawI = tag.attr('i');
    const i =
        rawI !== undefined ? parseXmlBoolean(rawI, '<a:rPr i>', errorCode, partPath) : undefined;
    const rawU = tag.attr('u');
    const u = rawU !== undefined ? trimXmlWs(rawU) : undefined;

    const rawStrike = tag.attr('strike');
    let strike: DrawingTextRunPr['strike'];
    if (rawStrike !== undefined) {
        const s = trimXmlWs(rawStrike);
        if (!STRIKE_TYPES.has(s)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid strike ${JSON.stringify(rawStrike)} on <a:rPr> in ${partPath}`,
                { path: partPath },
            );
        }
        strike = s as DrawingTextRunPr['strike'];
    }

    const rawBaseline = tag.attr('baseline');
    const baseline =
        rawBaseline !== undefined
            ? parsePercentage(
                  rawBaseline,
                  isStrict,
                  'percentage',
                  '<a:rPr baseline>',
                  errorCode,
                  partPath,
              )
            : undefined;

    let fill: DrawingFill | undefined;
    let latin: string | undefined;
    let ea: string | undefined;
    let cs: string | undefined;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (isDrawingFillTag(child, dmlNs)) {
            fill = readDrawingFill(r, child, dmlNs, errorCode, partPath);
            return;
        }
        if (child.name === 'latin') {
            latin = child.attr('typeface');
        } else if (child.name === 'ea') {
            ea = child.attr('typeface');
        } else if (child.name === 'cs') {
            cs = child.attr('typeface');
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
        baseline,
        fill,
        latin,
        ea,
        cs,
    };
}
