import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 自定义数字格式定义（对应 `<numFmt>`，ECMA-376 Part 1 §18.8.30）。
 * @public
 */
export interface NumFmt {
    readonly numFmtId: number;
    /** 经 `ST_Xstring` 单趟解码后的格式字符串。 */
    readonly formatCode: string;
}

/**
 * 流式读取 `<numFmts>` 容器节点下的全部 `<numFmt>` 子元素。
 */
export function readNumFmts(r: XmlReader, partPath: string): readonly NumFmt[] {
    const numFmts: NumFmt[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'numFmt')) {
            return;
        }
        numFmts.push(readNumFmt(child, partPath));
    });
    return numFmts;
}

/**
 * 读取单个 `<numFmt>` 元素（供 `<numFmts>` 与 `<dxf>` 复用）。
 */
export function readNumFmt(tag: XmlStartTag, partPath: string): NumFmt {
    const rawId = tag.attr('numFmtId');
    const numFmtId = rawId !== undefined ? parseUnsignedInt(rawId) : undefined;
    if (numFmtId === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid or missing numFmtId ${JSON.stringify(rawId)} on <numFmt> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawCode = tag.attr('formatCode');
    if (rawCode === undefined) {
        throw new XlsxError('INVALID_STYLES', `Missing formatCode on <numFmt> in ${partPath}`, {
            path: partPath,
        });
    }

    return {
        numFmtId,
        formatCode: decodeXstring(rawCode),
    };
}
