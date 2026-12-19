import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseWholeRowOrColumnSqref } from '../../common/cell-ref.js';
import type { PartParseContext } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';

/** 读取允许整行、整列简写的标准属性，按元素诊断并保留原文。 */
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
    const parsed = parseWholeRowOrColumnSqref(sqref);
    if (!parsed) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid sqref ${JSON.stringify(sqref)} on <${element}> in ${partPath}`,
            { path: partPath, cellRef: sqref },
        );
    }

    if (parsed.hadShorthand) {
        ctx.warn(
            'INVALID_VALUE',
            `Whole-row or whole-column reference ${JSON.stringify(sqref)} on <${element}>/@sqref in ${partPath}`,
            { element, attribute: 'sqref', rawValue: sqref },
        );
    }
    return sqref;
}
