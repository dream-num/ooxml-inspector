import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

const HEX_RGB_PATTERN = /^[0-9A-Fa-f]{8}$/;

/**
 * SpreadsheetML 通用颜色定义（对应 `CT_Color`，ECMA-376 Part 1 §18.3.1.15）。
 * @public
 */
export interface StyleColor {
    readonly auto: boolean | undefined;
    readonly indexed: number | undefined;
    readonly rgb: string | undefined;
    readonly theme: number | undefined;
    readonly tint: number | undefined;
}

/**
 * 校验并规范化 8 位十六进制 `ST_UnsignedIntHex` 颜色字符串（`AARRGGBB`）。
 */
export function parseHexRgb(
    raw: string,
    partPath: string,
    elementName: string,
    errorCode: XlsxErrorCode = 'INVALID_STYLES',
    cellRef?: string,
): string {
    const trimmed = raw.trim();
    if (!HEX_RGB_PATTERN.test(trimmed)) {
        throw new XlsxError(
            errorCode,
            `Invalid rgb ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            cellRef !== undefined ? { path: partPath, cellRef } : { path: partPath },
        );
    }
    return trimmed;
}

/**
 * 读取任意 `CT_Color` 元素的属性（`<color>`、`<fgColor>`、`<bgColor>`、`<tabColor>` 等）。
 */
export function readStyleColor(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode = 'INVALID_STYLES',
    cellRef?: string,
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
            ? parseHexRgb(rawRgb, partPath, tag.name, errorCode, cellRef)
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
