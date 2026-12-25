import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { FEATURE_PROPERTY_NS, isSpreadsheetNs } from '../../common/namespace.js';
import { type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import {
    parseUnrestrictedXmlDouble,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlToken,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { MC_NS } from '../shared/mce.js';

const code = 'INVALID_FEATURE_PROPERTY_BAGS';

/** 功能属性包标量（[MS-XLSX] §5.36）。i 的无界整数以规范化十进制字符串保存。 @public */
export type FeaturePropertyValue =
    | { readonly type: 'bagId'; readonly value: number }
    | { readonly type: 'i'; readonly value: string }
    | { readonly type: 's'; readonly value: string }
    | { readonly type: 'b'; readonly value: boolean }
    | { readonly type: 'd'; readonly value: number }
    | { readonly type: 'rel'; readonly value: string };

/** 属性包内的键值对。数组中各项独立指定类型，保留顺序与重复值。 @public */
export type FeatureProperty = { readonly k: string } & (
    | FeaturePropertyValue
    | { readonly type: 'a'; readonly items: readonly FeaturePropertyValue[] }
);

/** 功能属性包（§2.6.233）。type 和属性键均保留文件中的字符串。 @public */
export interface FeaturePropertyBag {
    readonly type: string;
    readonly extRef: string | undefined;
    readonly bagExtId: number | undefined;
    readonly att: string | undefined;
    readonly properties: readonly FeatureProperty[];
}

/** 功能属性包集合（§2.1.22）。bagExt 与 bag 是两个独立的有序列表。 @public */
export interface FeaturePropertyBagsPart extends XmlPartModel {
    readonly count: number | undefined;
    readonly bagExts: readonly { readonly extLst: readonly UnknownExtension[] }[];
    readonly bags: readonly FeaturePropertyBag[];
    readonly extLst: readonly UnknownExtension[];
}

class BagReader {
    private smlNs: string | undefined;
    constructor(
        readonly r: XmlReader,
        readonly path: string,
    ) {}
    invalid(reason: string): never {
        throw new XlsxError(code, `${reason} in ${this.path}`, { path: this.path });
    }
    required(tag: XmlStartTag, name: string) {
        return tag.attr(name) ?? this.invalid(`Missing ${name} on <${tag.name}>`);
    }
    optionalUint(tag: XmlStartTag, key: string) {
        const raw = tag.attr(key);
        if (raw === undefined) return;
        return this.token(raw, parseUnsignedInt, key);
    }
    token<T>(raw: string, parse: (s: string) => T | undefined, key: string) {
        return parseXmlToken(raw, parse) ?? this.invalid(`Invalid ${key}`);
    }
    unexpected(tag: XmlStartTag): never {
        return this.invalid(`Unexpected <${tag.name}>`);
    }
    children(visit: (child: XmlStartTag) => void) {
        let hasAlternate = false;
        this.r.readChildren((child) => {
            if (child.namespace === FEATURE_PROPERTY_NS) visit(child);
            else if (isSpreadsheetNs(child.namespace)) this.unexpected(child);
            else if (child.namespace === MC_NS && child.name === 'AlternateContent')
                hasAlternate = true;
        });
        return hasAlternate;
    }
    withExtensions(visit?: (child: XmlStartTag) => void) {
        let extLst: readonly UnknownExtension[] | undefined;
        this.children((child) => {
            if (extLst) this.unexpected(child);
            if (child.name === 'extLst') {
                extLst = readExtLst(
                    this.r,
                    (ns) => {
                        if (ns === FEATURE_PROPERTY_NS)
                            this.invalid('Unexpected feature property inside extLst');
                        if (!isSpreadsheetNs(ns)) return false;
                        this.smlNs ??= ns;
                        if (this.smlNs !== ns) this.invalid('Mixed SpreadsheetML namespaces');
                        return true;
                    },
                    code,
                    this.path,
                );
            } else if (visit) visit(child);
            else this.unexpected(child);
        });
        return extLst ?? [];
    }
    scalar(tag: XmlStartTag): FeaturePropertyValue {
        const raw = this.r.readSimpleText() ?? this.invalid(`Unexpected child in <${tag.name}>`);
        const type = tag.name;
        switch (type) {
            case 'bagId':
                return { type, value: this.token(raw, parseUnsignedInt, type) };
            case 'i': {
                const text = trimXmlWs(raw);
                if (!/^[+-]?\d+$/.test(text)) this.invalid('Invalid integer');
                const digits = text.replace(/^[+-]?0*/, '') || '0';
                return {
                    type,
                    value: text.startsWith('-') && digits !== '0' ? `-${digits}` : digits,
                };
            }
            case 's':
            case 'rel':
                return { type, value: raw };
            case 'b':
                return { type, value: this.token(raw, parseXmlBoolean, type) };
            case 'd':
                return { type, value: this.token(raw, parseUnrestrictedXmlDouble, type) };
            default:
                return this.unexpected(tag);
        }
    }
    bag(tag: XmlStartTag): FeaturePropertyBag {
        const type = this.required(tag, 'type');
        const bagExtId = this.optionalUint(tag, 'bagExtId');
        const properties: FeatureProperty[] = [];
        const requiredKey = requiredPropertyKey(type);
        const hasAlternate = this.children((child) => {
            const k = this.required(child, 'k');
            const isMapping = requiredKey === 'MappedFeaturePropertyBags' && k === requiredKey;
            if (k === requiredKey && child.name !== (isMapping ? 'a' : 'bagId'))
                this.invalid(`Invalid property ${k} in ${type}`);
            if (type === 'Checkbox' && k === 'default' && child.name !== 'i')
                this.invalid('Expected integer for Checkbox default');
            if (child.name === 'a') {
                const items: FeaturePropertyValue[] = [];
                const hasAlternateItem = this.children((item) => {
                    if (item.attr('k') !== undefined) this.invalid('Unexpected k on array item');
                    if (isMapping && item.name !== 'bagId') this.unexpected(item);
                    items.push(this.scalar(item));
                });
                if (isMapping && !items.length && !hasAlternateItem)
                    this.invalid(`Empty ${k} in ${type}`);
                properties.push({ type: 'a', k, items });
            } else properties.push({ k, ...this.scalar(child) });
        });
        // 非常规替代位不选支，不能据此断言必需键缺失。
        if (requiredKey && !hasAlternate && !properties.some((p) => p.k === requiredKey))
            this.invalid(`Missing ${requiredKey} in ${type}`);
        return { type, extRef: tag.attr('extRef'), att: tag.attr('att'), bagExtId, properties };
    }
}

// §2.3.9 仅核对已定义类型的局部键和值形态，索引不解引用。
function requiredPropertyKey(type: string) {
    switch (type) {
        case 'XFComplements':
        case 'DXFComplements':
            return 'MappedFeaturePropertyBags';
        case 'XFControls':
            return 'CellControl';
        case 'XFComplement':
            return 'XFControls';
    }
}

export function parseFeaturePropertyBagsPart(part: Part): FeaturePropertyBagsPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const reader = new BagReader(r, part.path);
        const root = r.readRoot();
        if (root.name !== 'FeaturePropertyBags' || root.namespace !== FEATURE_PROPERTY_NS)
            reader.invalid('Expected FeaturePropertyBags');
        const count = reader.optionalUint(root, 'count');
        const bags: FeaturePropertyBag[] = [];
        const bagExts: Array<{ readonly extLst: readonly UnknownExtension[] }> = [];
        const extLst = reader.withExtensions((child) => {
            if (child.name === 'bagExt' && !bags.length)
                bagExts.push({ extLst: reader.withExtensions() });
            else if (child.name === 'bag') bags.push(reader.bag(child));
            else reader.unexpected(child);
        });
        return { ...createXmlPartBase(part, bytes), count, bagExts, bags, extLst };
    });
}
