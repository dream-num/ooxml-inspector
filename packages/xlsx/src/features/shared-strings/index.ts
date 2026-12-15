import { XmlDocument } from '@ooxml-inspector/xml';

import { isSpreadsheetNode, spreadsheetChildren } from '../../common/namespace.js';
import { extractRichText } from '../../common/text.js';
import { XlsxError } from '../../errors.js';

/**
 * 解析 `sharedStrings.xml` 为按 0-based 索引排列的字符串数组。
 * 底层 UTF-8 与 XML 语法错误以 `XmlError` 原样透出；根元素非 `<sst>` 时抛出 `XlsxError('INVALID_SHARED_STRINGS')`。
 */
export function parseSharedStrings(bytes: Uint8Array, partPath: string): string[] {
    const doc = XmlDocument.parseBytes(bytes);
    if (!isSpreadsheetNode(doc.root, 'sst')) {
        throw new XlsxError(
            'INVALID_SHARED_STRINGS',
            `Expected root element <sst> in ${partPath}, got <${doc.root.name}>`,
            { path: partPath },
        );
    }

    return spreadsheetChildren(doc.root, 'si').map((si) => extractRichText(si));
}
