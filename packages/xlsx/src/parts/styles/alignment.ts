import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseSignedInt, parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 水平对齐枚举（`ST_HorizontalAlignment`，ECMA-376 Part 1 §18.18.40）。
 * @public
 */
export type HorizontalAlignment =
    | 'general'
    | 'left'
    | 'center'
    | 'right'
    | 'fill'
    | 'justify'
    | 'centerContinuous'
    | 'distributed';

/**
 * 垂直对齐枚举（`ST_VerticalAlignment`，ECMA-376 Part 1 §18.18.88）。
 * @public
 */
export type VerticalAlignment = 'top' | 'center' | 'bottom' | 'justify' | 'distributed';

/**
 * 单元格对齐定义（对应 `<alignment>`，ECMA-376 Part 1 §18.8.1）。
 * @public
 */
export interface CellAlignment {
    readonly horizontal: HorizontalAlignment | undefined;
    readonly vertical: VerticalAlignment | undefined;
    readonly textRotation: number | undefined;
    readonly wrapText: boolean | undefined;
    readonly indent: number | undefined;
    readonly relativeIndent: number | undefined;
    readonly justifyLastLine: boolean | undefined;
    readonly shrinkToFit: boolean | undefined;
    readonly readingOrder: number | undefined;
}

const HORIZONTAL_ALIGNMENTS = new Set<string>([
    'general',
    'left',
    'center',
    'right',
    'fill',
    'justify',
    'centerContinuous',
    'distributed',
]);

const VERTICAL_ALIGNMENTS = new Set<string>(['top', 'center', 'bottom', 'justify', 'distributed']);

/**
 * 读取 `<alignment>` 元素属性（供 `<xf>` 与 `<dxf>` 复用）。
 */
export function readCellAlignment(tag: XmlStartTag, partPath: string): CellAlignment {
    const rawHorizontal = tag.attr('horizontal');
    let horizontal: HorizontalAlignment | undefined;
    if (rawHorizontal !== undefined) {
        if (!HORIZONTAL_ALIGNMENTS.has(rawHorizontal)) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid horizontal ${JSON.stringify(rawHorizontal)} on <alignment> in ${partPath}`,
                { path: partPath },
            );
        }
        horizontal = rawHorizontal as HorizontalAlignment;
    }

    const rawVertical = tag.attr('vertical');
    let vertical: VerticalAlignment | undefined;
    if (rawVertical !== undefined) {
        if (!VERTICAL_ALIGNMENTS.has(rawVertical)) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid vertical ${JSON.stringify(rawVertical)} on <alignment> in ${partPath}`,
                { path: partPath },
            );
        }
        vertical = rawVertical as VerticalAlignment;
    }

    const textRotation = parseOptionalUint(tag.attr('textRotation'), 'textRotation', partPath);
    const wrapText = parseOptionalBool(tag.attr('wrapText'), 'wrapText', partPath);
    const indent = parseOptionalUint(tag.attr('indent'), 'indent', partPath);

    const rawRelativeIndent = tag.attr('relativeIndent');
    let relativeIndent: number | undefined;
    if (rawRelativeIndent !== undefined) {
        relativeIndent = parseSignedInt(rawRelativeIndent);
        if (relativeIndent === undefined) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid relativeIndent ${JSON.stringify(rawRelativeIndent)} on <alignment> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const justifyLastLine = parseOptionalBool(
        tag.attr('justifyLastLine'),
        'justifyLastLine',
        partPath,
    );
    const shrinkToFit = parseOptionalBool(tag.attr('shrinkToFit'), 'shrinkToFit', partPath);
    const readingOrder = parseOptionalUint(tag.attr('readingOrder'), 'readingOrder', partPath);

    return {
        horizontal,
        vertical,
        textRotation,
        wrapText,
        indent,
        relativeIndent,
        justifyLastLine,
        shrinkToFit,
        readingOrder,
    };
}

function parseOptionalUint(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <alignment> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <alignment> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
