import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError, type XlsxErrorCode } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { MC_NS } from '../shared/mce.js';

export const RICH_DATA = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
export const RICH_TYPES = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
export const RICH_WEB = 'http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage';
export const RICH_RELS = 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel';

const supportRoots = new Set([
    'arrayData',
    'spbStructures',
    'supportingPropertyBags',
    'richStyleSheet',
    'webImagesSrd',
]);

export function readPart<T>(
    part: Part,
    ns: string,
    name: string,
    code: XlsxErrorCode,
    read: (ctx: RichReader, tag: XmlStartTag) => T,
): XmlPartModel & T {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const ctx = new RichReader(r, ns, part.path, code, supportRoots.has(name));
        const root = r.readRoot();
        if (root.namespace !== ns || root.name !== name) ctx.fail(`Expected <${name}> in ${ns}`);
        return { ...createXmlPartBase(part, bytes), ...read(ctx, root) };
    });
}

export class RichReader {
    private smlNs: string | undefined;
    constructor(
        readonly r: XmlReader,
        private readonly ns: string,
        readonly path: string,
        private readonly code: XlsxErrorCode,
        private readonly supporting: boolean,
    ) {}
    fail(reason: string): never {
        throw new XlsxError(this.code, `${reason} in ${this.path}`, { path: this.path });
    }
    required(tag: XmlStartTag, name: string): string {
        return tag.attr(name) ?? this.fail(`Missing ${name} on <${tag.name}>`);
    }
    scalar<T>(tag: XmlStartTag, name: string, parse: (value: string) => T | undefined): T {
        const v = trimXmlWs(this.required(tag, name));
        if (v === v.trim()) {
            const value = parse(v);
            if (value !== undefined) return value;
        }
        return this.fail(`Invalid ${name} on <${tag.name}>`);
    }
    uint(tag: XmlStartTag, name: string) {
        return this.scalar(tag, name, parseUnsignedInt);
    }
    boolean(tag: XmlStartTag, name: string) {
        return this.scalar(tag, name, parseXmlBoolean);
    }
    text(tag: XmlStartTag) {
        return this.r.readSimpleText() ?? this.fail(`Expected text inside <${tag.name}>`);
    }
    spreadsheetNamespace(ns: string | undefined) {
        if (!isSpreadsheetNs(ns)) return false;
        this.smlNs ??= ns;
        if (ns !== this.smlNs) this.fail('Mixed SpreadsheetML namespaces');
        return true;
    }
    children(tag: XmlStartTag, visit: (child: XmlStartTag) => void) {
        let hasAlternate = false;
        this.r.readChildren((child) => {
            if (child.namespace === this.ns) visit(child);
            else if (child.namespace === MC_NS && child.name === 'AlternateContent')
                hasAlternate = true;
            else if (
                isSpreadsheetNs(child.namespace) ||
                child.namespace === RICH_DATA ||
                child.namespace === RICH_TYPES ||
                (this.supporting && child.namespace === RICH_WEB) ||
                child.namespace === RICH_RELS
            )
                this.unexpected(tag, child);
        });
        return hasAlternate;
    }
    unexpected(tag: XmlStartTag, child: XmlStartTag): never {
        return this.fail(`Unexpected <${child.name}> in <${tag.name}>`);
    }
    leaf(tag: XmlStartTag) {
        this.children(tag, (child) => this.unexpected(tag, child));
    }
    withExtensions(tag: XmlStartTag, visit: (child: XmlStartTag) => void) {
        let ext: readonly UnknownExtension[] | undefined;
        this.children(tag, (child) => {
            if (ext) this.unexpected(tag, child);
            if (child.name === 'extLst')
                ext = readExtLst(
                    this.r,
                    this.supporting ? (ns) => this.spreadsheetNamespace(ns) : isSpreadsheetNs,
                    this.code,
                    this.path,
                );
            else visit(child);
        });
        return ext ?? [];
    }
    list<T>(
        tag: XmlStartTag,
        name: string,
        read: (child: XmlStartTag) => T,
        allowEmpty = false,
    ): readonly T[] {
        const items: T[] = [];
        const hasAlternate = this.children(tag, (child) => {
            if (child.name !== name) this.unexpected(tag, child);
            items.push(read(child));
        });
        if (!allowEmpty && !items.length && !(this.supporting && hasAlternate))
            this.fail(`Missing <${name}> in <${tag.name}>`);
        return items;
    }
}
