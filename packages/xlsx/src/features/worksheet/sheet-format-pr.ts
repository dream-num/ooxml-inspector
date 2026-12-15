import type { XmlNode } from '@ooxml-inspector/xml';

import {
    parseFiniteNumber,
    parseNonNegativeInt,
    parseUnsignedByte,
    parseXmlBoolean,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表全局默认布局属性（对应 `<sheetFormatPr>`，ECMA-376 Part 1 §18.3.1.81）。
 * @public
 */
export interface SheetFormatPr {
    readonly baseColWidth: number | undefined;
    readonly defaultColWidth: number | undefined;
    readonly defaultRowHeight: number;
    readonly customHeight: boolean;
    readonly zeroHeight: boolean;
    readonly outlineLevelRow: number;
    readonly outlineLevelCol: number;
    readonly thickTop: boolean;
    readonly thickBottom: boolean;
    /** 对应的底层 `<sheetFormatPr>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

/**
 * 解析 `<sheetFormatPr>` 元素节点。
 */
export function parseSheetFormatPr(node: XmlNode, partPath: string): SheetFormatPr {
    const rawDefaultRowHeight = node.attr('defaultRowHeight');
    if (rawDefaultRowHeight === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing required defaultRowHeight attribute on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }

    const defaultRowHeight = parseFiniteNumber(rawDefaultRowHeight);
    if (defaultRowHeight === undefined || defaultRowHeight < 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid defaultRowHeight ${JSON.stringify(rawDefaultRowHeight)} on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }

    const baseColWidth = parseOptionalAttr(
        node.attr('baseColWidth'),
        parseNonNegativeInt,
        'baseColWidth',
        partPath,
    );
    const defaultColWidth = parseOptionalNonNegativeDouble(
        node.attr('defaultColWidth'),
        'defaultColWidth',
        partPath,
    );

    const customHeight = parseOptionalBool(node.attr('customHeight'), 'customHeight', partPath);
    const zeroHeight = parseOptionalBool(node.attr('zeroHeight'), 'zeroHeight', partPath);
    const outlineLevelRow = parseOptionalByte(
        node.attr('outlineLevelRow'),
        'outlineLevelRow',
        partPath,
    );
    const outlineLevelCol = parseOptionalByte(
        node.attr('outlineLevelCol'),
        'outlineLevelCol',
        partPath,
    );
    const thickTop = parseOptionalBool(node.attr('thickTop'), 'thickTop', partPath);
    const thickBottom = parseOptionalBool(node.attr('thickBottom'), 'thickBottom', partPath);

    return {
        baseColWidth,
        defaultColWidth,
        defaultRowHeight,
        customHeight,
        zeroHeight,
        outlineLevelRow,
        outlineLevelCol,
        thickTop,
        thickBottom,
        rawXml: node,
    };
}

function parseOptionalAttr<T>(
    raw: string | undefined,
    parser: (value: string) => T | undefined,
    attrName: string,
    partPath: string,
): T | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parser(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalNonNegativeDouble(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    const parsed = parseOptionalAttr(raw, parseFiniteNumber, attrName, partPath);
    if (parsed !== undefined && parsed < 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid negative ${attrName} ${JSON.stringify(raw)} on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalBool(raw: string | undefined, attrName: string, partPath: string): boolean {
    if (raw === undefined) {
        return false;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalByte(raw: string | undefined, attrName: string, partPath: string): number {
    if (raw === undefined) {
        return 0;
    }
    const parsed = parseUnsignedByte(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
