import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseWorksheetRange } from '../../common/cell-ref.js';
import type { PartParseContext } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import { warnWorksheetRef } from './ref.js';

/**
 * 工作表声明的使用范围（对应 `<dimension>`，ECMA-376 Part 1 §18.3.1.35）。
 * @public
 */
export interface SheetDimension {
    /** 文件声明的区域引用原文。整行或整列简写记录 INVALID_VALUE。 */
    readonly ref: string;
}

/**
 * 读取 `<dimension>` 标签的 `ref` 属性。
 */
export function readDimension(tag: XmlStartTag, ctx: PartParseContext): SheetDimension {
    const partPath = ctx.path;
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Missing ref attribute on <dimension> in ${partPath}`,
            { path: partPath },
        );
    }

    const parsed = parseWorksheetRange(rawRef);
    if (!parsed || parsed.form === 'absolute') {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid <dimension> ref ${JSON.stringify(rawRef)} in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }

    if (parsed.form !== 'a1') warnWorksheetRef(ctx, tag.name, 'ref', rawRef);
    return { ref: rawRef };
}
