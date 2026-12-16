import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readRichText } from '../shared/rich-text.js';
import type { RichText } from '../shared/rich-text.js';

/**
 * `xl/sharedStrings.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.4.9 `<sst>`）。
 * @public
 */
export interface SharedStringsPart extends XmlPartModel {
    /** `<sst count>` 声明的引用总数提示（省略时为 `undefined`）。 */
    readonly count: number | undefined;
    /** `<sst uniqueCount>` 声明的去重条目数提示（省略时为 `undefined`）。 */
    readonly uniqueCount: number | undefined;
    /** 按 0-based 索引排列的 `<si>` 忠实富文本条目列表。 */
    readonly si: readonly RichText[];
}

/**
 * 通过 `XmlReader` 流式解析 `sharedStrings.xml` Part 为忠实的 `SharedStringsPart`。
 */
export function parseSharedStringsPart(part: Part): SharedStringsPart {
    const bytes = part.bytes();
    const partPath = part.path;
    let count: number | undefined;
    let uniqueCount: number | undefined;
    const si: RichText[] = [];

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'sst')) {
            throw new XlsxError(
                'INVALID_SHARED_STRINGS',
                `Expected root element <sst> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        const rawCount = root.attr('count');
        if (rawCount !== undefined) {
            count = parseUnsignedInt(rawCount);
            if (count === undefined) {
                throw new XlsxError(
                    'INVALID_SHARED_STRINGS',
                    `Invalid count ${JSON.stringify(rawCount)} on <sst> in ${partPath}`,
                    { path: partPath },
                );
            }
        }

        const rawUniqueCount = root.attr('uniqueCount');
        if (rawUniqueCount !== undefined) {
            uniqueCount = parseUnsignedInt(rawUniqueCount);
            if (uniqueCount === undefined) {
                throw new XlsxError(
                    'INVALID_SHARED_STRINGS',
                    `Invalid uniqueCount ${JSON.stringify(rawUniqueCount)} on <sst> in ${partPath}`,
                    { path: partPath },
                );
            }
        }

        r.readChildren((child) => {
            if (!isSpreadsheetTag(child, 'si')) {
                return;
            }
            si.push(readRichText(r, partPath, 'INVALID_SHARED_STRINGS'));
        });
    });

    return {
        path: partPath,
        rawPart: part,
        xmlDocument: createLazyXmlDocument(bytes),
        count,
        uniqueCount,
        si,
    };
}
