import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { DRAWINGML_MAIN_STRICT_NS } from '../common/namespace.js';
import {
    parseGuid,
    parsePercentage,
    parseSignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';
import {
    type DrawingEffectContainer,
    type DrawingEffectList,
    readEffectContainer,
} from './effects.js';
import { UNIVERSAL_MEASURE_PATTERN } from './geometry.js';
import { type DrawingHyperlink, readDrawingHyperlink } from './hyperlink.js';
import {
    isDrawingFillTag,
    readDrawingEffectList,
    readDrawingFill,
    readDrawingLineProperties,
} from './shape-props.js';
import type { DrawingFill, DrawingLineProperties } from './shape-props.js';
import { readBodyPr } from './text-body-properties.js';
import type { DrawingTextBodyPr } from './text-body-properties.js';
import { readAutoNumber, readBulletBlip, readBulletPercent } from './text-bullet.js';
import type {
    DrawingTextBullet,
    DrawingTextBulletColor,
    DrawingTextBulletFont,
    DrawingTextBulletSize,
} from './text-bullet.js';
import { readDrawingTextFontAttributes } from './text-font.js';
import type { DrawingTextFont } from './text-font.js';
export { readBodyPr };
export type { DrawingTextBodyPr };

/**
 * 下划线跟随文字轮廓或单独指定线条。
 * @public
 */
export type DrawingTextUnderlineLine =
    | { readonly type: 'uLnTx' }
    | { readonly type: 'uLn'; readonly ln: DrawingLineProperties };

/**
 * 下划线跟随文字填充或单独指定填充。
 * @public
 */
export type DrawingTextUnderlineFill =
    | { readonly type: 'uFillTx' }
    | { readonly type: 'uFill'; readonly fill: DrawingFill };

/**
 * 文本字符样式（`CT_TextCharacterProperties` / `<a:defRPr>` / `<a:rPr>` / `<a:endParaRPr>`）。
 * @public
 */
export interface DrawingTextRunPr {
    readonly kumimoji: boolean | undefined;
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
    readonly cap: 'none' | 'small' | 'all' | undefined;
    /** 字符间距，保留百分之一磅整数或带单位的度量值。 */
    readonly spc: number | string | undefined;
    readonly normalizeH: boolean | undefined;
    readonly baseline: number | undefined;
    readonly noProof: boolean | undefined;
    readonly dirty: boolean | undefined;
    readonly err: boolean | undefined;
    readonly smtClean: boolean | undefined;
    readonly smtId: number | undefined;
    readonly bmk: string | undefined;
    readonly ln: DrawingLineProperties | undefined;
    readonly fill: DrawingFill | undefined;
    /** 文字的直接效果列表，与效果图互斥。 */
    readonly effectLst: DrawingEffectList | undefined;
    readonly effectDag: DrawingEffectContainer | undefined;
    readonly highlight: DrawingColor | undefined;
    readonly underlineLine: DrawingTextUnderlineLine | undefined;
    readonly underlineFill: DrawingTextUnderlineFill | undefined;
    readonly latin: DrawingTextFont | undefined;
    readonly ea: DrawingTextFont | undefined;
    readonly cs: DrawingTextFont | undefined;
    readonly sym: DrawingTextFont | undefined;
    readonly hlinkClick: DrawingHyperlink | undefined;
    readonly hlinkMouseOver: DrawingHyperlink | undefined;
    /** 保留 <a:rtl/> 与省略整个元素的区别。 */
    readonly rtl: { readonly val: boolean | undefined } | undefined;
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
 * 段落间距（`CT_TextSpacing`）。spcPts 以百分之一磅计，spcPct 以千分之一百分点计。
 * @public
 */
export type DrawingTextSpacing =
    | { readonly type: 'spcPts'; readonly val: number }
    | { readonly type: 'spcPct'; readonly val: number };

/**
 * 段落制表位（`CT_TextTabStop`）。
 * @public
 */
export interface DrawingTextTabStop {
    /** 相对左边距的位置，保留 EMU 整数或带单位的度量值。 */
    readonly pos: number | string | undefined;
    readonly algn: 'l' | 'ctr' | 'r' | 'dec' | undefined;
}

/**
 * 段落属性（`CT_TextParagraphProperties` / `<a:pPr>`）。
 * @public
 */
export interface DrawingTextParagraphPr {
    /** 左边距，单位为 EMU。 */
    readonly marL: number | undefined;
    /** 右边距，单位为 EMU。 */
    readonly marR: number | undefined;
    readonly lvl: number | undefined;
    /** 首行缩进，单位为 EMU，可为负数。 */
    readonly indent: number | undefined;
    readonly algn: 'l' | 'ctr' | 'r' | 'just' | 'justLow' | 'dist' | 'thaiDist' | undefined;
    /** 默认制表间距，保留 EMU 整数或带单位的度量值。 */
    readonly defTabSz: number | string | undefined;
    readonly rtl: boolean | undefined;
    readonly eaLnBrk: boolean | undefined;
    readonly fontAlgn: 'auto' | 't' | 'ctr' | 'base' | 'b' | undefined;
    readonly latinLnBrk: boolean | undefined;
    readonly hangingPunct: boolean | undefined;
    readonly lnSpc: DrawingTextSpacing | undefined;
    readonly spcBef: DrawingTextSpacing | undefined;
    readonly spcAft: DrawingTextSpacing | undefined;
    readonly tabLst: readonly DrawingTextTabStop[] | undefined;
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

const PARA_ALGNS = ['l', 'ctr', 'r', 'just', 'justLow', 'dist', 'thaiDist'] as const;
const FONT_ALGNS = ['auto', 't', 'ctr', 'base', 'b'] as const;
const TAB_ALGNS = ['l', 'ctr', 'r', 'dec'] as const;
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
                bodyPr = readBodyPr(r, child, dmlNs, errorCode, partPath);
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
                lstStyle = readDrawingTextListStyle(r, child, dmlNs, errorCode, partPath);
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
            const parentName = tag.namespace === dmlNs ? `a:${tag.name}` : tag.name;
            throw new DrawingMlError(
                errorCode,
                `Unexpected or out-of-order <a:${child.name}> in <${parentName}> in ${partPath}`,
                { path: partPath },
            );
        }
        last = index;
        visit(child);
    });
}

function readAlignment<T extends string>(
    tag: XmlStartTag,
    name: 'algn' | 'fontAlgn',
    allowed: readonly T[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const token = trimXmlWs(raw);
    const value = allowed.find((v) => v === token);
    if (value === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Invalid ${name} ${JSON.stringify(raw)} on <a:${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    return value;
}

function readCoordinate32(
    tag: XmlStartTag,
    name: 'pos' | 'defTabSz',
    errorCode: DrawingMlErrorCode,
    partPath: string,
): number | string | undefined {
    const raw = tag.attr(name);
    return raw === undefined || UNIVERSAL_MEASURE_PATTERN.test(raw)
        ? raw
        : parseSignedInt(raw, `<a:${tag.name} ${name}>`, errorCode, partPath);
}

function readParagraphAttributes(
    tag: XmlStartTag,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    function integer(name: string, min: number, max: number) {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseSignedInt(raw, `<a:${tag.name} ${name}>`, errorCode, partPath, min, max);
    }
    function bool(name: string) {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseXmlBoolean(raw, `<a:${tag.name} ${name}>`, errorCode, partPath);
    }
    return {
        marL: integer('marL', 0, 51206400),
        marR: integer('marR', 0, 51206400),
        lvl: integer('lvl', 0, 8),
        indent: integer('indent', -51206400, 51206400),
        algn: readAlignment(tag, 'algn', PARA_ALGNS, errorCode, partPath),
        defTabSz: readCoordinate32(tag, 'defTabSz', errorCode, partPath),
        rtl: bool('rtl'),
        eaLnBrk: bool('eaLnBrk'),
        fontAlgn: readAlignment(tag, 'fontAlgn', FONT_ALGNS, errorCode, partPath),
        latinLnBrk: bool('latinLnBrk'),
        hangingPunct: bool('hangingPunct'),
    };
}

function assertNoDrawingChildren(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    r.readChildren((child) => {
        if (child.namespace === dmlNs)
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
    });
}

function readTextSpacing(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextSpacing {
    let spacing: DrawingTextSpacing | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (spacing !== undefined || (child.name !== 'spcPts' && child.name !== 'spcPct')) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        const raw = child.attr('val');
        if (raw === undefined) {
            throw new DrawingMlError(errorCode, `Missing val on <a:${child.name}> in ${partPath}`, {
                path: partPath,
            });
        }
        const context = `<a:${child.name} val>`;
        const strict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
        // 0 至 13200000 仅限制 Transitional 的整数分支，带百分号的值使用 ST_Percentage。
        let val: number;
        if (child.name === 'spcPts') {
            val = parseSignedInt(raw, context, errorCode, partPath, 0, 158400);
        } else if (!strict && !raw.endsWith('%')) {
            val = parseSignedInt(raw, context, errorCode, partPath, 0, 13200000);
        } else {
            val = parsePercentage(raw, strict, 'percentage', context, errorCode, partPath);
        }
        assertNoDrawingChildren(r, child, dmlNs, errorCode, partPath);
        spacing = { type: child.name, val };
    });
    if (spacing === undefined) {
        throw new DrawingMlError(errorCode, `Missing spacing in <a:${tag.name}> in ${partPath}`, {
            path: partPath,
        });
    }
    return spacing;
}

function readTabStops(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): readonly DrawingTextTabStop[] {
    const stops: DrawingTextTabStop[] = [];
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (stops.length >= 32) {
            throw new DrawingMlError(
                errorCode,
                `More than 32 tab stops in <a:tabLst> in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.name !== 'tab') {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:tabLst> in ${partPath}`,
                { path: partPath },
            );
        }
        stops.push({
            pos: readCoordinate32(child, 'pos', errorCode, partPath),
            algn: readAlignment(child, 'algn', TAB_ALGNS, errorCode, partPath),
        });
        assertNoDrawingChildren(r, child, dmlNs, errorCode, partPath);
    });
    return stops;
}

/**
 * 按 `a:CT_TextListStyle` 读取任意宿主元素下的 `a:defPPr`、`a:lvl1pPr` 至 `a:lvl9pPr` 和 `a:extLst`。
 * @public
 */
export function readDrawingTextListStyle(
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
    const attrs = readParagraphAttributes(tag, errorCode, partPath);
    const spacing: Partial<Record<'lnSpc' | 'spcBef' | 'spcAft', DrawingTextSpacing>> = {};
    let tabLst: readonly DrawingTextTabStop[] | undefined;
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
            case 'lnSpc':
            case 'spcBef':
            case 'spcAft':
                spacing[child.name] = readTextSpacing(r, child, dmlNs, errorCode, partPath);
                return;
            case 'tabLst':
                tabLst = readTabStops(r, dmlNs, errorCode, partPath);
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
                    font: readDrawingTextFontAttributes(child, errorCode, partPath),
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
    return {
        ...attrs,
        lnSpc: spacing.lnSpc,
        spcBef: spacing.spcBef,
        spcAft: spacing.spcAft,
        tabLst,
        bulletColor,
        bulletSize,
        bulletFont,
        bullet,
        defRPr,
        extLst,
    };
}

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
    const id = parseGuid(rawId, '<a:fld>', errorCode, partPath);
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

function readUnderlineFill(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingFill {
    let fill: DrawingFill | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (fill !== undefined || !isDrawingFillTag(child, dmlNs)) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:uFill> in ${partPath}`,
                { path: partPath },
            );
        }
        fill = readDrawingFill(r, child, dmlNs, errorCode, partPath);
    });
    if (fill === undefined) {
        throw new DrawingMlError(errorCode, `<a:uFill> requires a fill in ${partPath}`, {
            path: partPath,
        });
    }
    return fill;
}

function readCharacterDirection(
    tag: XmlStartTag,
    isStrict: boolean,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): boolean | undefined {
    const raw = tag.attr('val');
    if (raw === undefined) return undefined;
    // Transitional 的 ST_OnOff 在布尔值之外还接受两个精确的字符串。
    if (!isStrict && (raw === 'on' || raw === 'off')) return raw === 'on';
    return parseXmlBoolean(raw, '<a:rtl val>', errorCode, partPath);
}

function readRunAttributes(
    tag: XmlStartTag,
    isStrict: boolean,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    function bool(name: string): boolean | undefined {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseXmlBoolean(raw, `<a:${tag.name} ${name}>`, errorCode, partPath);
    }
    const rawSz = tag.attr('sz');
    const sz =
        rawSz !== undefined
            ? parseSignedInt(rawSz, `<a:${tag.name} sz>`, errorCode, partPath, 100, 400000)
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

    const rawCap = tag.attr('cap');
    const cap = rawCap === undefined ? undefined : trimXmlWs(rawCap);
    if (cap !== undefined && cap !== 'none' && cap !== 'small' && cap !== 'all') {
        throw new DrawingMlError(
            errorCode,
            `Invalid cap ${JSON.stringify(rawCap)} on <a:${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    const rawId = tag.attr('smtId');
    // xsd:unsignedInt 的值域包含零，词法允许 -0。
    const smtId =
        rawId === undefined
            ? undefined
            : parseSignedInt(rawId, `<a:${tag.name} smtId>`, errorCode, partPath, 0, 4294967295);
    return {
        kumimoji: bool('kumimoji'),
        lang: tag.attr('lang'),
        altLang: tag.attr('altLang'),
        sz,
        b: bool('b'),
        i: bool('i'),
        u,
        strike,
        kern,
        cap,
        spc,
        normalizeH: bool('normalizeH'),
        baseline,
        noProof: bool('noProof'),
        dirty: bool('dirty'),
        err: bool('err'),
        smtClean: bool('smtClean'),
        smtId,
        bmk: tag.attr('bmk'),
    } as const;
}

export function readRunPr(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextRunPr {
    const isStrict = dmlNs === DRAWINGML_MAIN_STRICT_NS;
    const attrs = readRunAttributes(tag, isStrict, errorCode, partPath);
    let ln: DrawingLineProperties | undefined;
    let fill: DrawingFill | undefined;
    let effectDag: DrawingEffectContainer | undefined;
    let effectLst: DrawingEffectList | undefined;
    let highlight: DrawingColor | undefined;
    let underlineLine: DrawingTextUnderlineLine | undefined;
    let underlineFill: DrawingTextUnderlineFill | undefined;
    let hlinkClick: DrawingHyperlink | undefined;
    let hlinkMouseOver: DrawingHyperlink | undefined;
    let rtl: DrawingTextRunPr['rtl'];
    const fonts: Partial<Record<'latin' | 'ea' | 'cs' | 'sym', DrawingTextFont>> = {};
    let extLst: readonly DrawingExtension[] = [];

    readPropertyChildren(r, tag, dmlNs, RUN_CHILDREN, errorCode, partPath, (child) => {
        if (isDrawingFillTag(child, dmlNs)) {
            fill = readDrawingFill(r, child, dmlNs, errorCode, partPath);
            return;
        }
        switch (child.name) {
            case 'ln':
                ln = readDrawingLineProperties(r, child, dmlNs, errorCode, partPath);
                return;
            case 'effectDag':
                effectDag = readEffectContainer(r, child, dmlNs, errorCode, partPath);
                return;
            case 'effectLst':
                effectLst = readDrawingEffectList(r, dmlNs, errorCode, partPath);
                return;
            case 'hlinkClick':
                hlinkClick = readDrawingHyperlink(r, child, dmlNs, errorCode, partPath);
                return;
            case 'hlinkMouseOver':
                hlinkMouseOver = readDrawingHyperlink(r, child, dmlNs, errorCode, partPath);
                return;
            case 'highlight':
                highlight = readDrawingColor(r, dmlNs, 'a:highlight', errorCode, partPath);
                return;
            case 'uLn':
                underlineLine = {
                    type: 'uLn',
                    ln: readDrawingLineProperties(r, child, dmlNs, errorCode, partPath),
                };
                return;
            case 'uFill':
                underlineFill = {
                    type: 'uFill',
                    fill: readUnderlineFill(r, dmlNs, errorCode, partPath),
                };
                return;
            case 'extLst':
                extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
                return;
            case 'uLnTx':
                underlineLine = { type: 'uLnTx' };
                break;
            case 'uFillTx':
                underlineFill = { type: 'uFillTx' };
                break;
            case 'rtl':
                rtl = { val: readCharacterDirection(child, isStrict, errorCode, partPath) };
                break;
            case 'latin':
            case 'ea':
            case 'cs':
            case 'sym':
                fonts[child.name] = readDrawingTextFontAttributes(child, errorCode, partPath);
                break;
            default:
                return;
        }
        // 以上未提前返回的分支均不允许 DrawingML 子元素。
        r.readChildren((nested) => {
            if (nested.namespace === dmlNs) {
                throw new DrawingMlError(
                    errorCode,
                    `Unexpected <a:${nested.name}> in <a:${child.name}> in ${partPath}`,
                    { path: partPath },
                );
            }
        });
    });

    return {
        ...attrs,
        ln,
        fill,
        effectLst,
        effectDag,
        highlight,
        underlineLine,
        underlineFill,
        latin: fonts.latin,
        ea: fonts.ea,
        cs: fonts.cs,
        sym: fonts.sym,
        hlinkClick,
        hlinkMouseOver,
        rtl,
        extLst,
    };
}
