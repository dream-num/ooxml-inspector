import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseSignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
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
export function readFonts(r: XmlReader, partPath: string): readonly Font[] {
    const fonts: Font[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'font')) {
            return;
        }
        fonts.push(readFont(r, partPath));
    });
    return fonts;
}

/**
 * 流式读取单个 `<font>` 元素的全部子属性（供 `<fonts>` 与 `<dxf>` 复用）。
 */
export function readFont(r: XmlReader, partPath: string): Font {
    let name: string | undefined;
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

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        switch (child.name) {
            case 'name': {
                assertNotDuplicate(name, 'name', partPath);
                const rawVal = child.attr('val');
                if (rawVal === undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Missing val attribute on <font>/<name> in ${partPath}`,
                        { path: partPath },
                    );
                }
                name = decodeXstring(rawVal);
                break;
            }
            case 'charset': {
                assertNotDuplicate(charset, 'charset', partPath);
                const rawVal = child.attr('val');
                const parsed = rawVal !== undefined ? parseSignedInt(rawVal) : undefined;
                if (parsed === undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <font>/<charset> in ${partPath}`,
                        { path: partPath },
                    );
                }
                charset = parsed;
                break;
            }
            case 'family': {
                assertNotDuplicate(family, 'family', partPath);
                const rawVal = child.attr('val');
                const parsed = rawVal !== undefined ? parseSignedInt(rawVal) : undefined;
                if (parsed === undefined || parsed < 0 || parsed > 14) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <font>/<family> in ${partPath}`,
                        { path: partPath },
                    );
                }
                family = parsed;
                break;
            }
            case 'b':
                assertNotDuplicate(b, 'b', partPath);
                b = readBoolProperty(child, partPath);
                break;
            case 'i':
                assertNotDuplicate(i, 'i', partPath);
                i = readBoolProperty(child, partPath);
                break;
            case 'strike':
                assertNotDuplicate(strike, 'strike', partPath);
                strike = readBoolProperty(child, partPath);
                break;
            case 'outline':
                assertNotDuplicate(outline, 'outline', partPath);
                outline = readBoolProperty(child, partPath);
                break;
            case 'shadow':
                assertNotDuplicate(shadow, 'shadow', partPath);
                shadow = readBoolProperty(child, partPath);
                break;
            case 'condense':
                assertNotDuplicate(condense, 'condense', partPath);
                condense = readBoolProperty(child, partPath);
                break;
            case 'extend':
                assertNotDuplicate(extend, 'extend', partPath);
                extend = readBoolProperty(child, partPath);
                break;
            case 'color':
                assertNotDuplicate(color, 'color', partPath);
                color = readStyleColor(child, partPath);
                break;
            case 'sz': {
                assertNotDuplicate(sz, 'sz', partPath);
                const rawVal = child.attr('val');
                const parsed = rawVal !== undefined ? parseXmlDouble(rawVal) : undefined;
                if (parsed === undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <font>/<sz> in ${partPath}`,
                        { path: partPath },
                    );
                }
                sz = parsed;
                break;
            }
            case 'u': {
                assertNotDuplicate(u, 'u', partPath);
                const rawVal = child.attr('val');
                if (rawVal === undefined) {
                    u = 'single';
                } else {
                    if (!UNDERLINE_VALUES.has(rawVal)) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Invalid val ${JSON.stringify(rawVal)} on <font>/<u> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    u = rawVal as UnderlineValue;
                }
                break;
            }
            case 'vertAlign': {
                assertNotDuplicate(vertAlign, 'vertAlign', partPath);
                const rawVal = child.attr('val');
                if (rawVal === undefined || !VERT_ALIGN_VALUES.has(rawVal)) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <font>/<vertAlign> in ${partPath}`,
                        { path: partPath },
                    );
                }
                vertAlign = rawVal as VerticalAlignFont;
                break;
            }
            case 'scheme': {
                assertNotDuplicate(scheme, 'scheme', partPath);
                const rawVal = child.attr('val');
                if (rawVal === undefined || !FONT_SCHEME_VALUES.has(rawVal)) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Invalid or missing val ${JSON.stringify(rawVal)} on <font>/<scheme> in ${partPath}`,
                        { path: partPath },
                    );
                }
                scheme = rawVal as FontScheme;
                break;
            }
        }
    });

    return {
        name,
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

function readBoolProperty(tag: XmlStartTag, partPath: string): boolean {
    const rawVal = tag.attr('val');
    if (rawVal === undefined) {
        return true;
    }
    const parsed = parseXmlBoolean(rawVal);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid boolean val ${JSON.stringify(rawVal)} on <font>/<${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function assertNotDuplicate(current: unknown, tagName: string, partPath: string): void {
    if (current !== undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Duplicate <${tagName}> element inside <font> in ${partPath}`,
            { path: partPath },
        );
    }
}
