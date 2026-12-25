import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseWorksheetSqref } from '../../common/cell-ref.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/** 读取允许整行、整列简写和显式绝对标记的标准属性，保留完整原文。 */
export function readWorksheetSqref(tag: XmlStartTag, partPath: string): string {
    const element = tag.name;
    const sqref = tag.attr('sqref');
    if (sqref === undefined || trimXmlWs(sqref).length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing or empty sqref on <${element}> in ${partPath}`,
            { path: partPath },
        );
    }
    validateWorksheetSqref(sqref, element, partPath);
    return sqref;
}

export function validateWorksheetSqref(sqref: string, element: string, partPath: string): void {
    if (!parseWorksheetSqref(sqref)) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid sqref ${JSON.stringify(sqref)} on <${element}> in ${partPath}`,
            { path: partPath, cellRef: sqref },
        );
    }
}
