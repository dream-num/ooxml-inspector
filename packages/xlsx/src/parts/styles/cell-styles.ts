import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 命名单元格样式定义（对应 `<cellStyle>`，ECMA-376 Part 1 §18.8.7）。
 * @public
 */
export interface CellStyle {
    readonly name: string | undefined;
    readonly xfId: number;
    readonly builtinId: number | undefined;
    readonly iLevel: number | undefined;
    readonly hidden: boolean | undefined;
    readonly customBuiltin: boolean | undefined;
}

/**
 * 流式读取 `<cellStyles>` 容器节点下的全部 `<cellStyle>` 子元素。
 */
export function readCellStyles(r: XmlReader, partPath: string): readonly CellStyle[] {
    const styles: CellStyle[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'cellStyle')) {
            return;
        }
        styles.push(readCellStyle(child, partPath));
    });
    return styles;
}

function readCellStyle(tag: XmlStartTag, partPath: string): CellStyle {
    const rawXfId = tag.attr('xfId');
    const xfId = rawXfId !== undefined ? parseUnsignedInt(rawXfId) : undefined;
    if (xfId === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid or missing xfId ${JSON.stringify(rawXfId)} on <cellStyle> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawName = tag.attr('name');
    const name = rawName !== undefined ? decodeXstring(rawName) : undefined;

    const builtinId = parseOptionalUint(tag.attr('builtinId'), 'builtinId', partPath);
    const iLevel = parseOptionalUint(tag.attr('iLevel'), 'iLevel', partPath);
    const hidden = parseOptionalBool(tag.attr('hidden'), 'hidden', partPath);
    const customBuiltin = parseOptionalBool(tag.attr('customBuiltin'), 'customBuiltin', partPath);

    return {
        name,
        xfId,
        builtinId,
        iLevel,
        hidden,
        customBuiltin,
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
            `Invalid ${attrName} ${JSON.stringify(raw)} on <cellStyle> in ${partPath}`,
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
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <cellStyle> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
