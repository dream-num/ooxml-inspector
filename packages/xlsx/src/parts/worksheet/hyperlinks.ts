import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseWorksheetRange } from '../../common/cell-ref.js';
import { getRelTagAttr, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import { warnWorksheetRef } from './ref.js';

/**
 * 工作表超链接定义（对应 `<hyperlink>`，ECMA-376 Part 1 §18.3.1.47）。
 * @public
 */
export interface Hyperlink {
    /** 文件声明的区域引用原文（对应 `ST_Ref` 属性 `ref`）。整行、整列简写或绝对标记记录 INVALID_VALUE。 */
    readonly ref: string;
    /** 超链接自身的修订标识（xr:uid），独立于关系编号。 */
    readonly uid: string | undefined;
    /** 指向工作表 `.rels` 中外部超链接关系的 `r:id`（工作簿内跳转时通常省略）。 */
    readonly rId: string | undefined;
    readonly location: string | undefined;
    readonly tooltip: string | undefined;
    readonly display: string | undefined;
}

/**
 * 流式读取 `<hyperlinks>` 容器节点下的全部 `<hyperlink>` 子元素。
 */
export function readHyperlinks(r: XmlReader, ctx: PartParseContext): readonly Hyperlink[] {
    const partPath = ctx.path;
    const out: Hyperlink[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'hyperlink')) {
            return;
        }
        out.push(readHyperlink(child, ctx));
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<hyperlinks> requires at least one <hyperlink> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readHyperlink(tag: XmlStartTag, ctx: PartParseContext): Hyperlink {
    const partPath = ctx.path;
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError('INVALID_WORKSHEET', `Missing ref on <hyperlink> in ${partPath}`, {
            path: partPath,
        });
    }
    const parsed = parseWorksheetRange(rawRef);
    if (!parsed) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid ref ${JSON.stringify(rawRef)} on <hyperlink> in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }

    if (parsed.form !== 'a1') warnWorksheetRef(ctx, tag.name, 'ref', rawRef);
    const rawLocation = tag.attr('location');
    const rawTooltip = tag.attr('tooltip');
    const rawDisplay = tag.attr('display');

    return {
        ref: rawRef,
        uid: readRevisionUid(tag, partPath, 'INVALID_WORKSHEET'),
        rId: getRelTagAttr(tag, 'id'),
        location: rawLocation !== undefined ? decodeXstring(rawLocation) : undefined,
        tooltip: rawTooltip !== undefined ? decodeXstring(rawTooltip) : undefined,
        display: rawDisplay !== undefined ? decodeXstring(rawDisplay) : undefined,
    };
}
