import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseXmlBoolean } from '../../common/xml-attr.js';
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

/**
 * `xm:sqref`（[MS-XLSX] §2.6.147 CT_Sqref）。text 保留引用原文，省略的属性为 undefined。
 * @public
 */
export interface XmSqref {
    readonly text: string;
    readonly edited: boolean | undefined;
    readonly split: boolean | undefined;
    readonly adjusted: boolean | undefined;
    readonly adjust: boolean | undefined;
}

export function readXmSqref(r: XmlReader, tag: XmlStartTag, path: string): XmSqref {
    function flag(name: string) {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = parseXmlBoolean(raw);
        if (value === undefined) throw invalid(path, `Invalid ${name} on xm:sqref`);
        return value;
    }
    const edited = flag('edited');
    const split = flag('split');
    const adjusted = flag('adjusted');
    const adjust = flag('adjust');
    if (adjusted && !adjust) throw invalid(path, 'Adjusted xm:sqref requires adjust="true"');

    const text = r.readText();
    return { text, edited, split, adjusted, adjust };
}
