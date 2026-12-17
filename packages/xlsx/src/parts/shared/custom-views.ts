import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    parseSignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

const errorCodes = {
    workbook: 'INVALID_WORKBOOK',
    worksheet: 'INVALID_WORKSHEET',
    chartsheet: 'INVALID_CHARTSHEET',
} as const;
type ViewHost = keyof typeof errorCodes;
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

/** 三种自定义视图各自按所在 Part 的顺序读取，GUID 只在当前集合内判重。 */
export function readCustomViews<T extends { readonly guid: string }>(
    r: XmlReader,
    container: XmlStartTag,
    path: string,
    host: ViewHost,
    read: (view: XmlStartTag) => T,
): readonly T[] {
    const name = host === 'workbook' ? 'customWorkbookView' : 'customSheetView';
    const views: T[] = [];
    const seen = new Set<string>();
    r.readChildren((child) => {
        if (child.namespace !== container.namespace) return;
        if (child.name !== name)
            throw new XlsxError(
                errorCodes[host],
                `Unexpected <${child.name}> in <${container.name}> in ${path}`,
                { path },
            );
        const view = read(child);
        if (seen.has(view.guid))
            throw new XlsxError(errorCodes[host], `Duplicate guid on <${name}> in ${path}`, {
                path,
            });
        seen.add(view.guid);
        views.push(view);
    });
    if (views.length === 0 && host !== 'chartsheet')
        throw new XlsxError(errorCodes[host], `Empty <${container.name}> in ${path}`, { path });
    return views;
}

export function viewAttributes(tag: XmlStartTag, path: string, host: ViewHost) {
    function invalid(name: string): never {
        throw new XlsxError(
            errorCodes[host],
            `Invalid or missing ${name} on <${tag.name}> in ${path}`,
            {
                path,
            },
        );
    }
    function optional<T>(name: string, parse: (value: string) => T | undefined) {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        if (trimXmlWs(raw) !== raw.trim()) invalid(name);
        return parse(raw) ?? invalid(name);
    }
    function choice<const T extends string>(name: string, allowed: readonly T[]) {
        const value = tag.attr(name);
        if (value === undefined) return undefined;
        return allowed.find((v) => v === value) ?? invalid(name);
    }
    function uint(name: string) {
        return optional(name, parseUnsignedInt);
    }
    function scale() {
        const value = uint('scale');
        if (value === undefined || (value === 0 && host === 'worksheet')) return value;
        if (value < 10 || value > 400) invalid('scale');
        return value;
    }
    const guid = trimXmlWs(tag.attr('guid') ?? '');
    if (!GUID.test(guid)) invalid('guid');
    return {
        guid,
        invalid,
        uint,
        choice,
        scale,
        int: (name: string) => optional(name, parseSignedInt),
        flag: (name: string) => optional(name, parseXmlBoolean),
        state: () => choice('state', ['visible', 'hidden', 'veryHidden']),
    };
}

/** 视图内的标准子元素均为可选单例。 */
export function readViewChildren(
    r: XmlReader,
    view: XmlStartTag,
    path: string,
    host: ViewHost,
    order: readonly string[],
    read: (child: XmlStartTag) => void,
) {
    let last = -1;
    r.readChildren((child) => {
        if (child.namespace !== view.namespace) return;
        const position = order.indexOf(child.name);
        if (position <= last)
            throw new XlsxError(
                errorCodes[host],
                `Unexpected, duplicate or out-of-order <${child.name}> in <${view.name}> in ${path}`,
                { path },
            );
        last = position;
        read(child);
    });
}
