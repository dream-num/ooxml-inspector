import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseWorksheetRange } from '../../common/cell-ref.js';
import { isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import { warnWorksheetRef } from './ref.js';

/**
 * 工作表中的单个合并单元格区域（对应 `<mergeCell>`，ECMA-376 Part 1 §18.3.1.54）。
 * @public
 */
export interface MergeCell {
    /** 文件声明的区域引用原文。单行简写或绝对标记记录 INVALID_VALUE。 */
    readonly ref: string;
}

/**
 * 流式读取 `<mergeCells>` 容器节点下的全部 `<mergeCell>` 子元素。
 */
export function readMergeCells(r: XmlReader, ctx: PartParseContext): readonly MergeCell[] {
    const merges: MergeCell[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'mergeCell')) {
            return;
        }
        merges.push(readMergeCell(child, ctx));
    });
    return merges;
}

function readMergeCell(tag: XmlStartTag, ctx: PartParseContext): MergeCell {
    const partPath = ctx.path;
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Missing ref attribute on <mergeCell> in ${partPath}`,
            { path: partPath },
        );
    }

    const parsed = parseWorksheetRange(rawRef);
    if (
        !parsed ||
        parsed.form === 'wholeColumn' ||
        (parsed.form === 'wholeRow' && parsed.range.startRow !== parsed.range.endRow)
    ) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid <mergeCell> ref ${JSON.stringify(rawRef)} in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }

    if (parsed.form !== 'a1') warnWorksheetRef(ctx, tag.name, 'ref', rawRef);
    return { ref: rawRef };
}
