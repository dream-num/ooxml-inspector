import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

import { readExtLst } from './ext-lst.js';

const XR10 = 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision10';
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

/** 切片器视图和缓存共用的属性与列表读取。 */
export class SlicerReader {
    constructor(
        readonly r: XmlReader,
        readonly path: string,
        readonly code: XlsxErrorCode,
    ) {}
    invalid(reason: string): never {
        throw new XlsxError(this.code, `${reason} in ${this.path}`, { path: this.path });
    }
    attr<T>(tag: XmlStartTag, key: string, parse: (v: string) => T | undefined): T | undefined {
        const raw = tag.attr(key);
        if (raw === undefined) return;
        return parse(raw) ?? this.invalid(`Invalid ${key} on <${tag.name}>`);
    }
    uint(tag: XmlStartTag, key: string) {
        return this.attr(tag, key, parseUnsignedInt);
    }
    requiredUint(tag: XmlStartTag, key: string) {
        return this.uint(tag, key) ?? this.invalid(`Missing ${key} on <${tag.name}>`);
    }
    bool(tag: XmlStartTag, key: string) {
        return this.attr(tag, key, parseXmlBoolean);
    }
    text(tag: XmlStartTag, key: string) {
        return this.attr(tag, key, decodeXstring);
    }
    requiredText(tag: XmlStartTag, key: string) {
        return this.text(tag, key) || this.invalid(`Missing or empty ${key} on <${tag.name}>`);
    }
    uid(tag: XmlStartTag) {
        const raw = tag.attr('uid', XR10);
        const value = raw === undefined ? undefined : trimXmlWs(raw);
        if (value !== undefined && !GUID.test(value)) this.invalid('Invalid xr10:uid');
        return value;
    }
    readExtensions<T = never>(known?: (uri: string | undefined) => T | null | undefined) {
        return readExtLst<T>(
            this.r,
            isSpreadsheetNs,
            this.code,
            this.path,
            known ? (_r, _tag, uri) => known(uri) : undefined,
        );
    }
    leafList<T>(name: string, read: (tag: XmlStartTag) => T): readonly T[] {
        const items: T[] = [];
        this.r.readChildren((tag) => {
            if (tag.namespace !== X14 || tag.name !== name) this.invalid(`Expected x14:${name}`);
            items.push(read(tag));
            this.r.readChildren((nested) =>
                this.invalid(`Unexpected <${nested.name}> in x14:${name}`),
            );
        });
        if (!items.length) this.invalid(`Missing x14:${name}`);
        return items;
    }
}
