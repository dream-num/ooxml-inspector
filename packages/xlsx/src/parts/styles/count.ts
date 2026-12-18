import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

export function readOptionalCount(tag: XmlStartTag, partPath: string): number | undefined {
    const raw = tag.attr('count');
    if (raw === undefined) return undefined;
    const count = parseUnsignedInt(raw);
    if (count === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid count ${JSON.stringify(raw)} on <${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    return count;
}
