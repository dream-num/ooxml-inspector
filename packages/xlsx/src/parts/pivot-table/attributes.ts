import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import { XlsxError } from '../../errors.js';

export function oneOf<const T extends string>(...values: T[]) {
    return (raw: string) => values.find((value) => value === raw);
}

export function reference(raw: string) {
    return parseCellRange(raw) ? raw : undefined;
}

export function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_PIVOT_TABLE', `${reason} in ${path}`, { path });
}

export function optional<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (raw: string) => T | undefined,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const value = parse(raw);
    if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`);
    return value;
}

export function required<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (raw: string) => T | undefined,
): T {
    const value = optional(tag, path, name, parse);
    if (value === undefined) throw invalid(path, `Missing ${name} on <${tag.name}>`);
    return value;
}
