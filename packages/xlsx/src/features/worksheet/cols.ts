import type { XmlNode } from '@ooxml-inspector/xml';

import { isSpreadsheetNode } from '../../common/namespace.js';
import {
    parseFiniteNumber,
    parseNonNegativeInt,
    parsePositiveInt,
    parseUnsignedByte,
    parseXmlBoolean,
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
    /** 列宽（以常规样式字体的最大数字字符宽度计，含边距补偿）。 */
    readonly width: number | undefined;
    /** 对应 `styles.xml` `<cellXfs>` 的 0-based 列默认样式索引（XML 属性 `style`）。 */
    readonly styleIndex: number | undefined;
    readonly hidden: boolean;
    readonly bestFit: boolean;
    readonly customWidth: boolean;
    readonly outlineLevel: number;
    readonly collapsed: boolean;
    readonly phonetic: boolean;
    /** 对应的底层 `<col>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

/**
 * 解析单个 `<cols>` 容器节点下的全部 `<col>` 子元素。
 */
export function parseCols(colsNode: XmlNode, partPath: string): readonly Col[] {
    const cols: Col[] = [];

    colsNode.forEachChild((colNode) => {
        if (!isSpreadsheetNode(colNode, 'col')) {
            return;
        }
        const rawMin = colNode.attr('min');
        const rawMax = colNode.attr('max');
        const min = rawMin !== undefined ? parsePositiveInt(rawMin) : undefined;
        const max = rawMax !== undefined ? parsePositiveInt(rawMax) : undefined;

        if (min === undefined || max === undefined || min > max) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid <col> range min=${JSON.stringify(rawMin)} max=${JSON.stringify(rawMax)} in ${partPath}`,
                { path: partPath },
            );
        }

        const rawWidth = colNode.attr('width');
        let width: number | undefined;
        if (rawWidth !== undefined) {
            const parsedWidth = parseFiniteNumber(rawWidth);
            if (parsedWidth === undefined || parsedWidth < 0) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Invalid width ${JSON.stringify(rawWidth)} on <col> in ${partPath}`,
                    { path: partPath },
                );
            }
            width = parsedWidth;
        }

        const rawStyle = colNode.attr('style');
        let styleIndex: number | undefined;
        if (rawStyle !== undefined) {
            const parsedStyle = parseNonNegativeInt(rawStyle);
            if (parsedStyle === undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Invalid style ${JSON.stringify(rawStyle)} on <col> in ${partPath}`,
                    { path: partPath },
                );
            }
            styleIndex = parsedStyle;
        }

        const hidden = parseColBool(colNode.attr('hidden'), 'hidden', partPath);
        const bestFit = parseColBool(colNode.attr('bestFit'), 'bestFit', partPath);
        const customWidth = parseColBool(colNode.attr('customWidth'), 'customWidth', partPath);
        const collapsed = parseColBool(colNode.attr('collapsed'), 'collapsed', partPath);
        const phonetic = parseColBool(colNode.attr('phonetic'), 'phonetic', partPath);

        const rawOutline = colNode.attr('outlineLevel');
        let outlineLevel = 0;
        if (rawOutline !== undefined) {
            const parsedOutline = parseUnsignedByte(rawOutline);
            if (parsedOutline === undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Invalid outlineLevel ${JSON.stringify(rawOutline)} on <col> in ${partPath}`,
                    { path: partPath },
                );
            }
            outlineLevel = parsedOutline;
        }

        cols.push({
            min,
            max,
            width,
            styleIndex,
            hidden,
            bestFit,
            customWidth,
            outlineLevel,
            collapsed,
            phonetic,
            rawXml: colNode,
        });
    });

    return cols;
}

function parseColBool(raw: string | undefined, attrName: string, partPath: string): boolean {
    if (raw === undefined) {
        return false;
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
