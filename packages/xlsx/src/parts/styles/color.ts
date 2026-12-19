import type { XmlStartTag } from '@ooxml-inspector/xml';

import type { PartParseContext } from '../../common/part-base.js';
import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

const HEX_RGB_PATTERN = /^[0-9A-Fa-f]{8}$/;
const SIX_DIGIT_RGB_PATTERN = /^[0-9A-Fa-f]{6}$/;

/**
 * SpreadsheetML 通用颜色定义（对应 `CT_Color`，ECMA-376 Part 1 §18.3.1.15）。
 * @public
 */
export interface StyleColor {
    readonly auto: boolean | undefined;
    readonly indexed: number | undefined;
    /** 已放行的空值保留原始空白，省略属性时为 undefined。 */
    readonly rgb: string | undefined;
    readonly theme: number | undefined;
    readonly tint: number | undefined;
}

/**
 * 校验并规范化 8 位十六进制 `ST_UnsignedIntHex` 颜色字符串（`AARRGGBB`）。
 * 提供 `ctx` 时放行空白值，样式表还放行 6 位十六进制 `RRGGBB`，均记录 `INVALID_VALUE` 诊断。
 */
export function parseHexRgb(
    raw: string,
    partPath: string,
    elementName: string,
    errorCode: XlsxErrorCode = 'INVALID_STYLES',
    cellRef?: string,
    ctx?: PartParseContext,
): string {
    const trimmed = raw.trim();
    if (HEX_RGB_PATTERN.test(trimmed)) {
        return trimmed;
    }
    if (ctx !== undefined && trimmed === '') {
        ctx.warn(
            'INVALID_VALUE',
            `Empty rgb ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { element: elementName, attribute: 'rgb', rawValue: raw },
        );
        return raw;
    }
    if (
        ctx !== undefined &&
        errorCode === 'INVALID_STYLES' &&
        SIX_DIGIT_RGB_PATTERN.test(trimmed)
    ) {
        ctx.warn(
            'INVALID_VALUE',
            `6-digit hex rgb ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { element: elementName, attribute: 'rgb', rawValue: raw },
        );
        return trimmed;
    }
    throw new XlsxError(
        errorCode,
        `Invalid rgb ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
        cellRef !== undefined ? { path: partPath, cellRef } : { path: partPath },
    );
}

/**
 * 读取任意 `CT_Color` 元素的属性（`<color>`、`<fgColor>`、`<bgColor>`、`<tabColor>` 等）。
 */
export function readStyleColor(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode = 'INVALID_STYLES',
    cellRef?: string,
    ctx?: PartParseContext,
): StyleColor {
    const errOpts = cellRef !== undefined ? { path: partPath, cellRef } : { path: partPath };
    const rawAuto = tag.attr('auto');
    let auto: boolean | undefined;
    if (rawAuto !== undefined) {
        auto = parseXmlBoolean(rawAuto);
        if (auto === undefined) {
            throw new XlsxError(
                errorCode,
                `Invalid auto ${JSON.stringify(rawAuto)} on <${tag.name}> in ${partPath}`,
                errOpts,
            );
        }
    }

    const rawIndexed = tag.attr('indexed');
    let indexed: number | undefined;
    if (rawIndexed !== undefined) {
        indexed = parseUnsignedInt(rawIndexed);
        if (indexed === undefined) {
            throw new XlsxError(
                errorCode,
                `Invalid indexed ${JSON.stringify(rawIndexed)} on <${tag.name}> in ${partPath}`,
                errOpts,
            );
        }
    }

    const rawRgb = tag.attr('rgb');
    const rgb =
        rawRgb !== undefined
            ? parseHexRgb(rawRgb, partPath, tag.name, errorCode, cellRef, ctx)
            : undefined;

    const rawTheme = tag.attr('theme');
    let theme: number | undefined;
    if (rawTheme !== undefined) {
        theme = parseUnsignedInt(rawTheme);
        if (theme === undefined) {
            throw new XlsxError(
                errorCode,
                `Invalid theme ${JSON.stringify(rawTheme)} on <${tag.name}> in ${partPath}`,
                errOpts,
            );
        }
    }

    const rawTint = tag.attr('tint');
    let tint: number | undefined;
    if (rawTint !== undefined) {
        tint = parseXmlDouble(rawTint);
        if (tint === undefined || tint < -1 || tint > 1) {
            throw new XlsxError(
                errorCode,
                `Invalid tint ${JSON.stringify(rawTint)} on <${tag.name}> in ${partPath}`,
                errOpts,
            );
        }
    }

    return { auto, indexed, rgb, theme, tint };
}
