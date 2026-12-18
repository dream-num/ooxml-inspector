import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import { getRelTagAttr, isSpreadsheetTag } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { readRevisionUid } from '../shared/revision-uid.js';

/**
 * 工作表超链接定义（对应 `<hyperlink>`，ECMA-376 Part 1 §18.3.1.47）。
 * @public
 */
export interface Hyperlink {
    /** 规范化大写区域引用（对应 `ST_Ref` 属性 `ref`）。 */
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
export function readHyperlinks(r: XmlReader, partPath: string): readonly Hyperlink[] {
    const out: Hyperlink[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'hyperlink')) {
            return;
        }
        out.push(readHyperlink(child, partPath));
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

function readHyperlink(tag: XmlStartTag, partPath: string): Hyperlink {
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError('INVALID_WORKSHEET', `Missing ref on <hyperlink> in ${partPath}`, {
            path: partPath,
        });
    }
    const range = parseCellRange(rawRef);
    if (range === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid ref ${JSON.stringify(rawRef)} on <hyperlink> in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }

    const rawLocation = tag.attr('location');
    const rawTooltip = tag.attr('tooltip');
    const rawDisplay = tag.attr('display');

    return {
        ref: range.ref,
        uid: readRevisionUid(tag, partPath, 'INVALID_WORKSHEET'),
        rId: getRelTagAttr(tag, 'id'),
        location: rawLocation !== undefined ? decodeXstring(rawLocation) : undefined,
        tooltip: rawTooltip !== undefined ? decodeXstring(rawTooltip) : undefined,
        display: rawDisplay !== undefined ? decodeXstring(rawDisplay) : undefined,
    };
}
