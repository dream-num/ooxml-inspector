import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import type { PartParseContext } from '../../common/part-base.js';
import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtensionChild } from '../shared/ext-lst.js';

export { X14 } from '../../common/namespace.js';
export const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/i;

export function parseGuid(
    value: string,
    ctx: PartParseContext,
    field: 'x14:id' | 'x14:cfRule id' | 'xr2:uid',
) {
    const { path } = ctx;
    const guid = value.trim();
    if (!GUID.test(guid)) throw invalid(path, `Invalid ${field} GUID`);
    if (/[a-f]/.test(guid)) {
        if (field === 'xr2:uid') throw invalid(path, `Invalid ${field} GUID`);
        ctx.warn(
            'INVALID_VALUE',
            `Lowercase hexadecimal digits in ${field} GUID`,
            field === 'x14:id'
                ? { element: 'id', rawValue: value }
                : { element: 'cfRule', attribute: 'id', rawValue: value },
        );
    }
    return guid;
}

export function readSingleChild<T>(
    r: XmlReader,
    namespace: string,
    name: string,
    path: string,
    read: (child: XmlStartTag) => T,
): T {
    return readExtensionChild(r, namespace, name, path, read, 'INVALID_WORKSHEET');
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
