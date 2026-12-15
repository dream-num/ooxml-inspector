import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import {
    parseOutlineLevel,
    parsePositiveUnsignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表列范围定义（对应 `<col>`，ECMA-376 Part 1 §18.3.1.13）。
 * @public
 */
export interface Col {
    /** 生效起始列号（1-based，`1` 为 A 列）。 */
    readonly min: number;
    /** 生效结束列号（1-based，闭区间）。 */
    readonly max: number;
    /** 列宽（XML 属性 `width`）。 */
    readonly width: number | undefined;
    /** 对应 `styles.xml` `<cellXfs>` 的 0-based 列默认样式索引（XML 属性 `style`）。 */
    readonly style: number | undefined;
    readonly hidden: boolean | undefined;
    readonly bestFit: boolean | undefined;
    readonly customWidth: boolean | undefined;
    readonly outlineLevel: number | undefined;
    readonly collapsed: boolean | undefined;
    readonly phonetic: boolean | undefined;
}

/**
 * 流式读取单个 `<cols>` 容器节点下的全部 `<col>` 子元素。
 */
export function readCols(r: XmlReader, partPath: string): readonly Col[] {
    const cols: Col[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'col')) {
            return;
        }
        cols.push(readCol(child, partPath));
    });
    return cols;
}

function readCol(tag: XmlStartTag, partPath: string): Col {
    const rawMin = tag.attr('min');
    const rawMax = tag.attr('max');
    const min = rawMin !== undefined ? parsePositiveUnsignedInt(rawMin) : undefined;
    const max = rawMax !== undefined ? parsePositiveUnsignedInt(rawMax) : undefined;

    if (min === undefined || max === undefined || min > max) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid <col> range min=${JSON.stringify(rawMin)} max=${JSON.stringify(rawMax)} in ${partPath}`,
            { path: partPath },
        );
    }

    const rawWidth = tag.attr('width');
    let width: number | undefined;
    if (rawWidth !== undefined) {
        const parsedWidth = parseXmlDouble(rawWidth);
        if (parsedWidth === undefined || parsedWidth < 0) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid width ${JSON.stringify(rawWidth)} on <col> in ${partPath}`,
                { path: partPath },
            );
        }
        width = parsedWidth;
    }

    const rawStyle = tag.attr('style');
    let style: number | undefined;
    if (rawStyle !== undefined) {
        style = parseUnsignedInt(rawStyle);
        if (style === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid style ${JSON.stringify(rawStyle)} on <col> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const rawOutline = tag.attr('outlineLevel');
    let outlineLevel: number | undefined;
    if (rawOutline !== undefined) {
        outlineLevel = parseOutlineLevel(rawOutline);
        if (outlineLevel === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid outlineLevel ${JSON.stringify(rawOutline)} on <col> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return {
        min,
        max,
        width,
        style,
        hidden: parseOptionalBool(tag.attr('hidden'), 'hidden', partPath),
        bestFit: parseOptionalBool(tag.attr('bestFit'), 'bestFit', partPath),
        customWidth: parseOptionalBool(tag.attr('customWidth'), 'customWidth', partPath),
        outlineLevel,
        collapsed: parseOptionalBool(tag.attr('collapsed'), 'collapsed', partPath),
        phonetic: parseOptionalBool(tag.attr('phonetic'), 'phonetic', partPath),
    };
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
            'INVALID_WORKSHEET',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <col> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
