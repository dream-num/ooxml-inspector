import type { XmlStartTag } from '@ooxml-inspector/xml';

import {
    parseOutlineLevel,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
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
    readonly customHeight: boolean | undefined;
    readonly zeroHeight: boolean | undefined;
    readonly outlineLevelRow: number | undefined;
    readonly outlineLevelCol: number | undefined;
    readonly thickTop: boolean | undefined;
    readonly thickBottom: boolean | undefined;
}

/**
 * 读取 `<sheetFormatPr>` 标签属性。
 */
export function readSheetFormatPr(tag: XmlStartTag, partPath: string): SheetFormatPr {
    const rawDefaultRowHeight = tag.attr('defaultRowHeight');
    if (rawDefaultRowHeight === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing required defaultRowHeight attribute on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }

    const defaultRowHeight = parseXmlDouble(rawDefaultRowHeight);
    if (defaultRowHeight === undefined || defaultRowHeight < 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid defaultRowHeight ${JSON.stringify(rawDefaultRowHeight)} on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }

    const baseColWidth = parseOptionalAttr(
        tag.attr('baseColWidth'),
        parseUnsignedInt,
        'baseColWidth',
        partPath,
    );
    const defaultColWidth = parseOptionalNonNegativeDouble(
        tag.attr('defaultColWidth'),
        'defaultColWidth',
        partPath,
    );

    return {
        baseColWidth,
        defaultColWidth,
        defaultRowHeight,
        customHeight: parseOptionalAttr(
            tag.attr('customHeight'),
            parseXmlBoolean,
            'customHeight',
            partPath,
        ),
        zeroHeight: parseOptionalAttr(
            tag.attr('zeroHeight'),
            parseXmlBoolean,
            'zeroHeight',
            partPath,
        ),
        outlineLevelRow: parseOptionalAttr(
            tag.attr('outlineLevelRow'),
            parseOutlineLevel,
            'outlineLevelRow',
            partPath,
        ),
        outlineLevelCol: parseOptionalAttr(
            tag.attr('outlineLevelCol'),
            parseOutlineLevel,
            'outlineLevelCol',
            partPath,
        ),
        thickTop: parseOptionalAttr(tag.attr('thickTop'), parseXmlBoolean, 'thickTop', partPath),
        thickBottom: parseOptionalAttr(
            tag.attr('thickBottom'),
            parseXmlBoolean,
            'thickBottom',
            partPath,
        ),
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
    const parsed = parseOptionalAttr(raw, parseXmlDouble, attrName, partPath);
    if (parsed !== undefined && parsed < 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid negative ${attrName} ${JSON.stringify(raw)} on <sheetFormatPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
