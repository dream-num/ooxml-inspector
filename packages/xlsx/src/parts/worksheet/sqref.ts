import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseWorksheetSqref } from '../../common/cell-ref.js';
import { XlsxError } from '../../errors.js';

/** 读取允许整行、整列简写和显式绝对标记的标准属性，保留完整原文。 */
export function readWorksheetSqref(tag: XmlStartTag, partPath: string): string {
    const element = tag.name;
    const sqref = tag.attr('sqref');
    if (sqref === undefined || sqref.trim().length === 0) {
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
    const parsed = parseWorksheetSqref(sqref);
    // 非 XML 空白仅保留各元素原本支持的组合，避免将坏项解释为整行或整列。
    const invalidSeparator =
        /[^\S \t\r\n]/.test(sqref) &&
        (element === 'scenarios' ||
            (element === 'conditionalFormatting' ? parsed?.hadShorthand : sqref.includes('$')));
    if (!parsed || invalidSeparator) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid sqref ${JSON.stringify(sqref)} on <${element}> in ${partPath}`,
            { path: partPath, cellRef: sqref },
        );
    }
}
