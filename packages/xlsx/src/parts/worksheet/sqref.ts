import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseWorksheetSqref } from '../../common/cell-ref.js';
import type { PartParseContext } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import { warnWorksheetRef } from './ref.js';

/** 读取允许整行、整列简写和显式绝对标记的标准属性，按元素诊断并保留原文。 */
export function readWorksheetSqref(tag: XmlStartTag, ctx: PartParseContext): string {
    const partPath = ctx.path;
    const element = tag.name;
    const sqref = tag.attr('sqref');
    if (sqref === undefined || sqref.trim().length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing or empty sqref on <${element}> in ${partPath}`,
            { path: partPath },
        );
    }
    validateWorksheetSqref(sqref, element, ctx);
    return sqref;
}

export function validateWorksheetSqref(
    sqref: string,
    element: string,
    ctx: PartParseContext,
): void {
    const partPath = ctx.path;
    const parsed = parseWorksheetSqref(sqref);
    if (!parsed) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid sqref ${JSON.stringify(sqref)} on <${element}> in ${partPath}`,
            { path: partPath, cellRef: sqref },
        );
    }

    if (parsed.hasNonstandardRef) warnWorksheetRef(ctx, element, 'sqref', sqref);
}
