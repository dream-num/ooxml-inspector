import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { getRelTagAttr, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { isValidXmlDateTime } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

export type PivotCacheErrorCode = 'INVALID_PIVOT_CACHE_DEFINITION' | 'INVALID_PIVOT_CACHE_RECORDS';
const definition: PivotCacheErrorCode = 'INVALID_PIVOT_CACHE_DEFINITION';

export function invalid(path: string, reason: string, code: PivotCacheErrorCode = definition) {
    return new XlsxError(code, `${reason} in ${path}`, { path });
}

export function readLeaf(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: PivotCacheErrorCode = definition,
) {
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace))
            throw invalid(path, `Unexpected <${child.name}> in <${tag.name}>`, code);
    });
}

export function dateTime(raw: string): string | undefined {
    return isValidXmlDateTime(raw) ? raw.trim() : undefined;
}

export function optionalAttr(
    tag: XmlStartTag,
    path: string,
    code: PivotCacheErrorCode = definition,
) {
    return function read<T>(name: string, parse: (raw: string) => T | undefined): T | undefined {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = parse(raw);
        if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`, code);
        return value;
    };
}

export function requiredText(
    tag: XmlStartTag,
    name: string,
    path: string,
    code: PivotCacheErrorCode = definition,
) {
    const raw = tag.attr(name);
    if (raw === undefined) throw invalid(path, `Missing ${name} on <${tag.name}>`, code);
    return decodeXstring(raw);
}

export function relationshipId(tag: XmlStartTag, path: string) {
    const rId = getRelTagAttr(tag, 'id');
    if (rId !== undefined && !rId.trim()) throw invalid(path, `Empty r:id on <${tag.name}>`);
    return rId;
}
