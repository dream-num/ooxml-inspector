import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import { parseHexRgb, readStyleColor } from './color.js';
import type { StyleColor } from './color.js';

/**
 * 调色板 RGB 颜色项（对应 `<rgbColor>`，ECMA-376 Part 1 §18.8.34）。
 * @public
 */
export interface RgbColor {
    readonly rgb: string | undefined;
}

/**
 * 自定义调色板与最近颜色容器（对应 `<colors>`，ECMA-376 Part 1 §18.8.11）。
 * @public
 */
export interface StyleColors {
    readonly indexedColors: readonly RgbColor[];
    readonly mruColors: readonly StyleColor[];
}

/**
 * 流式读取 `<colors>` 容器节点。
 */
export function readStyleColors(
    r: XmlReader,
    partPath: string,
    ctx?: PartParseContext,
): StyleColors {
    let indexedColors: readonly RgbColor[] | undefined;
    let mruColors: readonly StyleColor[] | undefined;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        switch (child.name) {
            case 'indexedColors':
                if (indexedColors !== undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Duplicate <indexedColors> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                indexedColors = readIndexedColors(r, partPath, ctx);
                break;
            case 'mruColors':
                if (mruColors !== undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Duplicate <mruColors> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                mruColors = readMruColors(r, partPath, ctx);
                break;
        }
    });

    return {
        indexedColors: indexedColors ?? [],
        mruColors: mruColors ?? [],
    };
}

function readIndexedColors(
    r: XmlReader,
    partPath: string,
    ctx?: PartParseContext,
): readonly RgbColor[] {
    const colors: RgbColor[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'rgbColor')) {
            return;
        }
        colors.push(readRgbColor(child, partPath, ctx));
    });
    return colors;
}

function readRgbColor(tag: XmlStartTag, partPath: string, ctx?: PartParseContext): RgbColor {
    const rawRgb = tag.attr('rgb');
    return {
        rgb:
            rawRgb !== undefined
                ? parseHexRgb(rawRgb, partPath, 'rgbColor', 'INVALID_STYLES', undefined, ctx)
                : undefined,
    };
}

function readMruColors(
    r: XmlReader,
    partPath: string,
    ctx?: PartParseContext,
): readonly StyleColor[] {
    const colors: StyleColor[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'color')) {
            return;
        }
        colors.push(readStyleColor(child, partPath, 'INVALID_STYLES', undefined, ctx));
    });
    return colors;
}
