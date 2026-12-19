import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseSignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode, XlsxErrorOptions } from '../../errors.js';
import { readStyleColor } from './color.js';
import type { StyleColor } from './color.js';

/**
 * 字体下划线样式枚举（`ST_UnderlineValues`，ECMA-376 Part 1 §18.18.85）。
 * @public
 */
export type UnderlineValue = 'single' | 'double' | 'singleAccounting' | 'doubleAccounting' | 'none';

/**
 * 字体垂直对齐（上下标）枚举（`ST_VerticalAlignRun`，ECMA-376 Part 1 §22.9.2.17）。
 * @public
 */
export type VerticalAlignFont = 'baseline' | 'superscript' | 'subscript';

/**
 * 字体主题方案枚举（`ST_FontScheme`，ECMA-376 Part 1 §18.18.33）。
 * @public
 */
export type FontScheme = 'none' | 'major' | 'minor';

/**
 * 字体定义（对应 `<font>`，ECMA-376 Part 1 §18.8.22）。
 * @public
 */
export interface Font {
    readonly name: string | undefined;
    readonly charset: number | undefined;
    readonly family: number | undefined;
    readonly b: boolean | undefined;
    readonly i: boolean | undefined;
    readonly strike: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly shadow: boolean | undefined;
    readonly condense: boolean | undefined;
    readonly extend: boolean | undefined;
    readonly color: StyleColor | undefined;
    readonly sz: number | undefined;
    readonly u: UnderlineValue | undefined;
    readonly vertAlign: VerticalAlignFont | undefined;
    readonly scheme: FontScheme | undefined;
}

/**
 * 富文本运行段样式定义（对应 `<rPr>` / `CT_RPrElt`，ECMA-376 Part 1 §18.4.7）。
 * 与 `<font>` 的差异仅在于字体名元素为 `<rFont>`（字段名 `rFont`）。
 * @public
 */
export interface RunPr {
    readonly rFont: string | undefined;
    readonly charset: number | undefined;
    readonly family: number | undefined;
    readonly b: boolean | undefined;
    readonly i: boolean | undefined;
    readonly strike: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly shadow: boolean | undefined;
    readonly condense: boolean | undefined;
    readonly extend: boolean | undefined;
    readonly color: StyleColor | undefined;
    readonly sz: number | undefined;
    readonly u: UnderlineValue | undefined;
    readonly vertAlign: VerticalAlignFont | undefined;
    readonly scheme: FontScheme | undefined;
}

const UNDERLINE_VALUES = new Set<string>([
    'single',
    'double',
    'singleAccounting',
    'doubleAccounting',
    'none',
]);

const VERT_ALIGN_VALUES = new Set<string>(['baseline', 'superscript', 'subscript']);

const FONT_SCHEME_VALUES = new Set<string>(['none', 'major', 'minor']);

/**
 * 流式读取 `<fonts>` 容器节点下的全部 `<font>` 子元素。
 */
export function readFonts(r: XmlReader, partPath: string, ctx?: PartParseContext): readonly Font[] {
    const fonts: Font[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'font')) {
            return;
        }
        fonts.push(readFont(r, partPath, ctx));
    });
    return fonts;
}

/**
 * 流式读取单个 `<font>` 元素的全部子属性（供 `<fonts>` 与 `<dxf>` 复用）。
 */
export function readFont(r: XmlReader, partPath: string, ctx?: PartParseContext): Font {
    const { fontName, ...rest } = readFontProperties(
        r,
        partPath,
        'INVALID_STYLES',
        'font',
        'name',
        undefined,
        ctx,
    );
    return { name: fontName, ...rest };
}

/**
 * 流式读取单个富文本 `<rPr>` 元素的全部子属性（供 `<si>`、`<is>`、`<comment><text>` 复用）。
 */
export function readRunPr(
    r: XmlReader,
    partPath: string,
    errorCode: XlsxErrorCode,
    cellRef?: string,
): RunPr {
    const { fontName, ...rest } = readFontProperties(
        r,
        partPath,
        errorCode,
        'rPr',
        'rFont',
        cellRef,
    );
    return { rFont: fontName, ...rest };
}

interface ParsedFontProperties {
    readonly fontName: string | undefined;
    readonly charset: number | undefined;
    readonly family: number | undefined;
    readonly b: boolean | undefined;
    readonly i: boolean | undefined;
    readonly strike: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly shadow: boolean | undefined;
    readonly condense: boolean | undefined;
    readonly extend: boolean | undefined;
    readonly color: StyleColor | undefined;
    readonly sz: number | undefined;
    readonly u: UnderlineValue | undefined;
    readonly vertAlign: VerticalAlignFont | undefined;
    readonly scheme: FontScheme | undefined;
}

function readFontProperties(
    r: XmlReader,
    partPath: string,
    errorCode: XlsxErrorCode,
    parentName: 'font' | 'rPr',
    fontNameTag: 'name' | 'rFont',
    cellRef: string | undefined,
    ctx?: PartParseContext,
): ParsedFontProperties {
    let fontName: string | undefined;
    let charset: number | undefined;
    let family: number | undefined;
    let b: boolean | undefined;
    let i: boolean | undefined;
    let strike: boolean | undefined;
    let outline: boolean | undefined;
    let shadow: boolean | undefined;
    let condense: boolean | undefined;
    let extend: boolean | undefined;
    let color: StyleColor | undefined;
    let sz: number | undefined;
    let u: UnderlineValue | undefined;
    let vertAlign: VerticalAlignFont | undefined;
    let scheme: FontScheme | undefined;
    const errOpts: XlsxErrorOptions =
        cellRef !== undefined ? { path: partPath, cellRef } : { path: partPath };

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name === fontNameTag) {
            assertNotDuplicate(fontName, fontNameTag, parentName, partPath, errorCode, errOpts);
            const rawVal = child.attr('val');
            if (rawVal === undefined) {
                throw new XlsxError(
                    errorCode,
                    `Missing val attribute on <${parentName}>/<${fontNameTag}> in ${partPath}`,
                    errOpts,
                );
            }
            fontName = decodeXstring(rawVal);
            return;
        }
        switch (child.name) {
            case 'charset': {
                assertNotDuplicate(charset, 'charset', parentName, partPath, errorCode, errOpts);
                const rawVal = child.attr('val');
                const parsed = rawVal !== undefined ? parseSignedInt(rawVal) : undefined;
                if (parsed === undefined) {
                    throw new XlsxError(
                        errorCode,
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <${parentName}>/<charset> in ${partPath}`,
                        errOpts,
                    );
                }
                charset = parsed;
                break;
            }
            case 'family': {
                assertNotDuplicate(family, 'family', parentName, partPath, errorCode, errOpts);
                const rawVal = child.attr('val');
                const parsed = rawVal !== undefined ? parseSignedInt(rawVal) : undefined;
                if (parsed === undefined || parsed < 0 || parsed > 14) {
                    throw new XlsxError(
                        errorCode,
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <${parentName}>/<family> in ${partPath}`,
                        errOpts,
                    );
                }
                family = parsed;
                break;
            }
            case 'b':
                assertNotDuplicate(b, 'b', parentName, partPath, errorCode, errOpts);
                b = readBoolProperty(child, parentName, partPath, errorCode, errOpts);
                break;
            case 'i':
                assertNotDuplicate(i, 'i', parentName, partPath, errorCode, errOpts);
                i = readBoolProperty(child, parentName, partPath, errorCode, errOpts);
                break;
            case 'strike':
                assertNotDuplicate(strike, 'strike', parentName, partPath, errorCode, errOpts);
                strike = readBoolProperty(child, parentName, partPath, errorCode, errOpts);
                break;
            case 'outline':
                assertNotDuplicate(outline, 'outline', parentName, partPath, errorCode, errOpts);
                outline = readBoolProperty(child, parentName, partPath, errorCode, errOpts);
                break;
            case 'shadow':
                assertNotDuplicate(shadow, 'shadow', parentName, partPath, errorCode, errOpts);
                shadow = readBoolProperty(child, parentName, partPath, errorCode, errOpts);
                break;
            case 'condense':
                assertNotDuplicate(condense, 'condense', parentName, partPath, errorCode, errOpts);
                condense = readBoolProperty(child, parentName, partPath, errorCode, errOpts);
                break;
            case 'extend':
                assertNotDuplicate(extend, 'extend', parentName, partPath, errorCode, errOpts);
                extend = readBoolProperty(child, parentName, partPath, errorCode, errOpts);
                break;
            case 'color':
                assertNotDuplicate(color, 'color', parentName, partPath, errorCode, errOpts);
                color = readStyleColor(child, partPath, errorCode, cellRef, ctx);
                break;
            case 'sz': {
                assertNotDuplicate(sz, 'sz', parentName, partPath, errorCode, errOpts);
                const rawVal = child.attr('val');
                const parsed = rawVal !== undefined ? parseXmlDouble(rawVal) : undefined;
                if (parsed === undefined) {
                    throw new XlsxError(
                        errorCode,
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <${parentName}>/<sz> in ${partPath}`,
                        errOpts,
                    );
                }
                sz = parsed;
                break;
            }
            case 'u': {
                assertNotDuplicate(u, 'u', parentName, partPath, errorCode, errOpts);
                const rawVal = child.attr('val');
                if (rawVal === undefined) {
                    u = 'single';
                } else {
                    if (!UNDERLINE_VALUES.has(rawVal)) {
                        throw new XlsxError(
                            errorCode,
                            `Invalid val ${JSON.stringify(rawVal)} on <${parentName}>/<u> in ${partPath}`,
                            errOpts,
                        );
                    }
                    u = rawVal as UnderlineValue;
                }
                break;
            }
            case 'vertAlign': {
                assertNotDuplicate(
                    vertAlign,
                    'vertAlign',
                    parentName,
                    partPath,
                    errorCode,
                    errOpts,
                );
                const rawVal = child.attr('val');
                if (rawVal === undefined || !VERT_ALIGN_VALUES.has(rawVal)) {
                    throw new XlsxError(
                        errorCode,
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <${parentName}>/<vertAlign> in ${partPath}`,
                        errOpts,
                    );
                }
                vertAlign = rawVal as VerticalAlignFont;
                break;
            }
            case 'scheme': {
                assertNotDuplicate(scheme, 'scheme', parentName, partPath, errorCode, errOpts);
                const rawVal = child.attr('val');
                if (rawVal === undefined || !FONT_SCHEME_VALUES.has(rawVal)) {
                    throw new XlsxError(
                        errorCode,
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <${parentName}>/<scheme> in ${partPath}`,
                        errOpts,
                    );
                }
                scheme = rawVal as FontScheme;
                break;
            }
        }
    });

    return {
        fontName,
        charset,
        family,
        b,
        i,
        strike,
        outline,
        shadow,
        condense,
        extend,
        color,
        sz,
        u,
        vertAlign,
        scheme,
    };
}

function readBoolProperty(
    tag: XmlStartTag,
    parentName: 'font' | 'rPr',
    partPath: string,
    errorCode: XlsxErrorCode,
    errOpts: XlsxErrorOptions,
): boolean {
    const rawVal = tag.attr('val');
    if (rawVal === undefined) {
        return true;
    }
    const parsed = parseXmlBoolean(rawVal);
    if (parsed === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid boolean val ${JSON.stringify(rawVal)} on <${parentName}>/<${tag.name}> in ${partPath}`,
            errOpts,
        );
    }
    return parsed;
}

function assertNotDuplicate(
    current: unknown,
    tagName: string,
    parentName: 'font' | 'rPr',
    partPath: string,
    errorCode: XlsxErrorCode,
    errOpts: XlsxErrorOptions,
): void {
    if (current !== undefined) {
        throw new XlsxError(
            errorCode,
            `Duplicate <${tagName}> element inside <${parentName}> in ${partPath}`,
            errOpts,
        );
    }
}
