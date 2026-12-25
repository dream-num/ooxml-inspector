import type { PartParseContext } from '../../common/part-base.js';

/** 已校验的工作表区域声明保留原文，诊断只附着在所属元素。 */
export function warnWorksheetRef(
    ctx: PartParseContext,
    element: string,
    attribute: 'ref' | 'sqref',
    rawValue: string,
): void {
    ctx.warn(
        'INVALID_VALUE',
        `Absolute or whole-row/column reference ${JSON.stringify(rawValue)} on <${element}>/@${attribute} in ${ctx.path}`,
        { element, attribute, rawValue },
    );
}
