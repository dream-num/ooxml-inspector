import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { XlsxError } from '../../errors.js';

export const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

export function parseGuid(value: string, path: string, field: string) {
    const guid = value.trim();
    if (!GUID.test(guid)) throw invalid(path, `Invalid ${field} GUID`);
    return guid;
}

export function readSingleChild<T>(
    r: XmlReader,
    namespace: string,
    name: string,
    path: string,
    read: (child: XmlStartTag) => T,
): T {
    let result: T | undefined;
    r.readChildren((child) => {
        if (result !== undefined || child.namespace !== namespace || child.name !== name) {
            throw invalid(path, `Expected exactly one <${name}> in ${namespace}`);
        }
        result = read(child);
    });
    if (result === undefined) throw invalid(path, `Missing <${name}> in ${namespace}`);
    return result;
}

export function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path });
}
