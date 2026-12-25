import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

export function xmlToken<T>(parse: (value: string) => T | undefined) {
    return (raw: string) => {
        const value = trimXmlWs(raw);
        return value === value.trim() ? parse(value) : undefined;
    };
}

export function oneOf<const T extends string>(...values: T[]) {
    return (raw: string) => values.find((value) => value === raw);
}

export function reference(raw: string) {
    return parseCellRange(raw) ? raw : undefined;
}

export type PivotErrorCode =
    | 'INVALID_WORKSHEET'
    | 'INVALID_PIVOT_TABLE'
    | 'INVALID_PIVOT_CACHE_DEFINITION';

export function invalid(
    path: string,
    reason: string,
    code: PivotErrorCode = 'INVALID_PIVOT_TABLE',
) {
    return new XlsxError(code, `${reason} in ${path}`, { path });
}

export function optional<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (raw: string) => T | undefined,
    code: PivotErrorCode = 'INVALID_PIVOT_TABLE',
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const value = parse(raw);
    if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`, code);
    return value;
}

export function required<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (raw: string) => T | undefined,
    code: PivotErrorCode = 'INVALID_PIVOT_TABLE',
): T {
    const value = optional(tag, path, name, parse, code);
    if (value === undefined) throw invalid(path, `Missing ${name} on <${tag.name}>`, code);
    return value;
}
