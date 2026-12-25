import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, xmlSpace } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode, XlsxErrorOptions } from '../../errors.js';
import { readRunPr } from '../styles/fonts.js';
import type { RunPr } from '../styles/fonts.js';

/**
 * 东亚注音类型枚举（`ST_PhoneticType`，ECMA-376 Part 1 §18.18.56）。
 * @public
 */
export type PhoneticType = 'halfwidthKatakana' | 'fullwidthKatakana' | 'Hiragana' | 'noConversion';

/**
 * 东亚注音对齐方式枚举（`ST_PhoneticAlignment`，ECMA-376 Part 1 §18.18.55）。
 * @public
 */
export type PhoneticAlignment = 'noControl' | 'left' | 'center' | 'distributed';

/**
 * 单个富文本运行段（对应 `<r>` / `CT_RElt`，ECMA-376 Part 1 §18.4.4）。
 * @public
 */
export interface RichTextRun {
    readonly rPr: RunPr | undefined;
    /** 经 `ST_Xstring` 单趟解码后的运行段文本（对应 `<t>`）。 */
    readonly t: string;
    /** 运行段 `<t>` 生效的 `xml:space`（含继承）。`preserve` 为 `true`，`default` 为 `false`，无生效声明时省略。 */
    readonly preserveSpace?: boolean;
}

/**
 * 单个东亚注音运行段（对应 `<rPh>` / `CT_PhoneticRun`，ECMA-376 Part 1 §18.4.6）。
 * @public
 */
export interface PhoneticRun {
    /** 起始基准字符索引（`sb`）。 */
    readonly sb: number;
    /** 结束基准字符索引（`eb`）。 */
    readonly eb: number;
    /** 经 `ST_Xstring` 单趟解码后的注音文本（对应 `<t>`）。 */
    readonly t: string;
}

/**
 * 东亚注音属性（对应 `<phoneticPr>` / `CT_PhoneticPr`，ECMA-376 Part 1 §18.4.3）。
 * @public
 */
export interface PhoneticPr {
    readonly fontId: number;
    readonly type: PhoneticType | undefined;
    readonly alignment: PhoneticAlignment | undefined;
}

/**
 * SpreadsheetML 富文本容器忠实模型（对应 `CT_Rst`：`<si>`、`<is>`、`<comment>/<text>`）。
 * @public
 */
export interface RichText {
    /** 直系纯文本 `<t>`（经 `ST_Xstring` 解码）；采用富文本 `<r>` 形式时为 `undefined`。 */
    readonly t: string | undefined;
    /** 直系 `<t>` 生效的 `xml:space`（含继承）。`preserve` 为 `true`，`default` 为 `false`，无直系 `<t>` 或无生效声明时省略。 */
    readonly preserveSpace?: boolean;
    /** 富文本运行段 `<r>` 列表（按文档顺序；纯文本项为空数组 `[]`）。 */
    readonly r: readonly RichTextRun[];
    /** 东亚注音片段 `<rPh>` 列表（按文档顺序；省略时为空数组 `[]`）。 */
    readonly rPh: readonly PhoneticRun[];
    /** 东亚注音属性 `<phoneticPr>`（省略时为 `undefined`）。 */
    readonly phoneticPr: PhoneticPr | undefined;
}

const PHONETIC_TYPES = new Set<string>([
    'halfwidthKatakana',
    'fullwidthKatakana',
    'Hiragana',
    'noConversion',
]);

const PHONETIC_ALIGNMENTS = new Set<string>(['noControl', 'left', 'center', 'distributed']);

const RST_CHILD_ORDER = new Map<string, number>([
    ['t', 0],
    ['r', 1],
    ['rPh', 2],
    ['phoneticPr', 3],
]);

/**
 * 将 `RichText`（`CT_Rst`）提取为保留各段原始空白的纯文本（拼接 `<t>` 与全部 `<r>/<t>`，排除 `<rPh>` 东亚注音）。
 * @public
 */
export function richTextToPlainText(rt: RichText): string {
    if (rt.r.length === 0) {
        return rt.t ?? '';
    }
    let out = rt.t ?? '';
    for (const run of rt.r) {
        out += run.t;
    }
    return out;
}

/**
 * 通过 `XmlReader` 流式读取单个 `CT_Rst` 容器（`<si>`、`<is>`、`<comment>/<text>`）为忠实 `RichText`。
 */
export function readRichText(
    r: XmlReader,
    partPath: string,
    errorCode: XlsxErrorCode,
    cellRef?: string,
    containerSpace?: boolean,
): RichText {
    let preserveSpace: boolean | undefined;
    let t: string | undefined;
    const runs: RichTextRun[] = [];
    const phoneticRuns: PhoneticRun[] = [];
    let phoneticPr: PhoneticPr | undefined;
    let lastOrder = -1;
    const errOpts: XlsxErrorOptions =
        cellRef !== undefined ? { path: partPath, cellRef } : { path: partPath };

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        const order = RST_CHILD_ORDER.get(child.name);
        if (order !== undefined) {
            if (order < lastOrder) {
                throw new XlsxError(
                    errorCode,
                    `Invalid element order: <${child.name}> appears out of sequence in rich text of ${partPath}`,
                    errOpts,
                );
            }
            lastOrder = order;
        }
        switch (child.name) {
            case 't': {
                if (t !== undefined) {
                    throw new XlsxError(
                        errorCode,
                        `Duplicate <t> inside rich text element in ${partPath}`,
                        errOpts,
                    );
                }
                preserveSpace = xmlSpace(child, containerSpace);
                t = decodeXstring(r.readText());
                break;
            }
            case 'r':
                runs.push(
                    readRichTextRun(
                        r,
                        partPath,
                        errorCode,
                        cellRef,
                        errOpts,
                        xmlSpace(child, containerSpace),
                    ),
                );
                break;
            case 'rPh': {
                let baseLen = t?.length ?? 0;
                for (const run of runs) {
                    baseLen += run.t.length;
                }
                phoneticRuns.push(readPhoneticRun(r, child, partPath, errorCode, errOpts, baseLen));
                break;
            }
            case 'phoneticPr': {
                if (phoneticPr !== undefined) {
                    throw new XlsxError(
                        errorCode,
                        `Duplicate <phoneticPr> inside rich text element in ${partPath}`,
                        errOpts,
                    );
                }
                phoneticPr = readPhoneticPr(child, partPath, errorCode, errOpts);
                break;
            }
        }
    });

    return {
        t,
        ...(preserveSpace !== undefined && { preserveSpace }),
        r: runs,
        rPh: phoneticRuns,
        phoneticPr,
    };
}

/**
 * 读取 `<phoneticPr>` 元素属性（同时供 `CT_Rst` 与 `<worksheet>/<phoneticPr>` 复用）。
 */
export function readPhoneticPr(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
    errOpts: XlsxErrorOptions = { path: partPath },
): PhoneticPr {
    const rawFontId = tag.attr('fontId');
    const fontId = rawFontId !== undefined ? parseUnsignedInt(rawFontId) : undefined;
    if (fontId === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing fontId ${JSON.stringify(rawFontId)} on <phoneticPr> in ${partPath}`,
            errOpts,
        );
    }

    const rawType = tag.attr('type');
    let type: PhoneticType | undefined;
    if (rawType !== undefined) {
        if (!PHONETIC_TYPES.has(rawType)) {
            throw new XlsxError(
                errorCode,
                `Invalid type ${JSON.stringify(rawType)} on <phoneticPr> in ${partPath}`,
                errOpts,
            );
        }
        type = rawType as PhoneticType;
    }

    const rawAlignment = tag.attr('alignment');
    let alignment: PhoneticAlignment | undefined;
    if (rawAlignment !== undefined) {
        if (!PHONETIC_ALIGNMENTS.has(rawAlignment)) {
            throw new XlsxError(
                errorCode,
                `Invalid alignment ${JSON.stringify(rawAlignment)} on <phoneticPr> in ${partPath}`,
                errOpts,
            );
        }
        alignment = rawAlignment as PhoneticAlignment;
    }

    return { fontId, type, alignment };
}

function readRichTextRun(
    r: XmlReader,
    partPath: string,
    errorCode: XlsxErrorCode,
    cellRef: string | undefined,
    errOpts: XlsxErrorOptions,
    runSpace: boolean | undefined,
): RichTextRun {
    let preserveSpace: boolean | undefined;
    let rPr: RunPr | undefined;
    let t: string | undefined;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name === 'rPr') {
            if (rPr !== undefined) {
                throw new XlsxError(
                    errorCode,
                    `Duplicate <rPr> inside <r> in ${partPath}`,
                    errOpts,
                );
            }
            if (t !== undefined) {
                throw new XlsxError(
                    errorCode,
                    `Invalid element order: <rPr> must precede <t> inside <r> in ${partPath}`,
                    errOpts,
                );
            }
            rPr = readRunPr(r, partPath, errorCode, cellRef);
        } else if (child.name === 't') {
            if (t !== undefined) {
                throw new XlsxError(errorCode, `Duplicate <t> inside <r> in ${partPath}`, errOpts);
            }
            preserveSpace = xmlSpace(child, runSpace);
            t = decodeXstring(r.readText());
        }
    });

    if (t === undefined) {
        throw new XlsxError(errorCode, `Missing required <t> inside <r> in ${partPath}`, errOpts);
    }

    return { rPr, t, ...(preserveSpace !== undefined && { preserveSpace }) };
}

function readPhoneticRun(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
    errOpts: XlsxErrorOptions,
    baseTextLength: number,
): PhoneticRun {
    const rawSb = tag.attr('sb');
    const sb = rawSb !== undefined ? parseUnsignedInt(rawSb) : undefined;
    if (sb === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing sb ${JSON.stringify(rawSb)} on <rPh> in ${partPath}`,
            errOpts,
        );
    }

    const rawEb = tag.attr('eb');
    const eb = rawEb !== undefined ? parseUnsignedInt(rawEb) : undefined;
    if (eb === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing eb ${JSON.stringify(rawEb)} on <rPh> in ${partPath}`,
            errOpts,
        );
    }
    if (sb >= eb || eb > baseTextLength) {
        throw new XlsxError(
            errorCode,
            `Phonetic run range [${sb}, ${eb}) out of bounds for base text length ${baseTextLength} in ${partPath}`,
            errOpts,
        );
    }

    let t: string | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name === 't') {
            if (t !== undefined) {
                throw new XlsxError(
                    errorCode,
                    `Duplicate <t> inside <rPh> in ${partPath}`,
                    errOpts,
                );
            }
            t = decodeXstring(r.readText());
        }
    });

    if (t === undefined) {
        throw new XlsxError(errorCode, `Missing required <t> inside <rPh> in ${partPath}`, errOpts);
    }

    return { sb, eb, t };
}
