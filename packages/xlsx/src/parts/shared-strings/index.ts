import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { readRichText } from '../../common/text.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * `xl/sharedStrings.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.4.9 `<sst>`）。
 * @public
 */
export interface SharedStringsPart extends XmlPartModel {
    /** `<sst count>` 声明的引用总数提示（省略时为 `undefined`）。 */
    readonly count: number | undefined;
    /** `<sst uniqueCount>` 声明的去重条目数提示（省略时为 `undefined`）。 */
    readonly uniqueCount: number | undefined;
    /** 按 0-based 索引排列的解码后共享字符串列表（排除 `<rPh>` 拼音节点）。 */
    readonly strings: readonly string[];
}

/**
 * 通过 `XmlReader` 流式解析 `sharedStrings.xml` Part 为忠实的 `SharedStringsPart`。
 */
export function parseSharedStringsPart(part: Part): SharedStringsPart {
    const bytes = part.bytes();
    const partPath = part.path;
    let count: number | undefined;
    let uniqueCount: number | undefined;
    const strings: string[] = [];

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
            strings.push(readRichText(r));
        });
    });

    return {
        path: partPath,
        rawPart: part,
        xmlDocument: createLazyXmlDocument(bytes),
        count,
        uniqueCount,
        strings,
    };
}
