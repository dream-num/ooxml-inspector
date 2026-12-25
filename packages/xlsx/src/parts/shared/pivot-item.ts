import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnrestrictedXmlDouble,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
} from '../../common/xml-attr.js';
import { parseHexRgb } from '../styles/color.js';
import { MC_NS } from './mce.js';
import { xmlToken } from './pivot-attributes.js';
import {
    cacheBool,
    cacheInt,
    cacheUint,
    dateTime,
    invalid,
    optionalAttr,
    readLeaf,
    readTupleLeaf,
    requiredText,
} from './pivot-cache-attributes.js';
import type { PivotCacheErrorCode } from './pivot-cache-attributes.js';

/**
 * 共享项按元素名区分。空值 m 没有 v，日期保留 XML 日期时间文本。
 * @public
 */
export type PivotSharedItem = {
    readonly u: boolean | undefined;
    readonly f: boolean | undefined;
    readonly c: string | undefined;
    readonly cp: number | undefined;
    readonly x: readonly { readonly v: number | undefined }[];
} & (
    | { readonly type: 'b'; readonly v: boolean }
    | { readonly type: 'd'; readonly v: string }
    | (PivotSharedItemFormatting &
          (
              | { readonly type: 'm' }
              | { readonly type: 'n'; readonly v: number }
              | { readonly type: 's'; readonly v: string }
              | { readonly type: 'e'; readonly v: string }
          ))
);

/**
 * 空值、数值、字符串和错误共享项的格式与元组。
 * @public
 */
export interface PivotSharedItemFormatting {
    readonly in: number | undefined;
    readonly bc: string | undefined;
    readonly fc: string | undefined;
    readonly i: boolean | undefined;
    readonly un: boolean | undefined;
    readonly st: boolean | undefined;
    readonly b: boolean | undefined;
    readonly tpls: readonly {
        readonly c: number | undefined;
        readonly tpl: readonly {
            readonly fld: number | undefined;
            readonly hier: number | undefined;
            readonly item: number;
        }[];
    }[];
}

// 元组缓存的字段和层次索引互斥。其他共享项沿用各自的既有读取规则。
export function readPivotItem(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: PivotCacheErrorCode,
    host?: 'tupleCache',
): PivotSharedItem {
    const tupleCache = host === 'tupleCache';
    const boolean = tupleCache ? cacheBool : parseXmlBoolean;
    const uint = tupleCache ? cacheUint : parseUnsignedInt;
    const attr = optionalAttr(tag, path, code);
    const type = tag.name;
    const x: { v: number | undefined }[] = [];
    const tpls: PivotSharedItemFormatting['tpls'][number][] = [];
    const common = {
        u: attr('u', boolean),
        f: attr('f', boolean),
        c: attr('c', decodeXstring),
        cp: attr('cp', uint),
        x,
    };
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (tupleCache && child.namespace !== tag.namespace)
            throw invalid(path, 'Mixed tuple entry namespaces', code);
        if (child.name === 'x') {
            x.push({
                v: optionalAttr(child, path, code)('v', tupleCache ? cacheInt : parseSignedInt),
            });
            if (tupleCache) readTupleLeaf(r, child, path);
            else readLeaf(r, child, path, code);
        } else if (
            child.name === 'tpls' &&
            type !== 'b' &&
            type !== 'd' &&
            !x.length &&
            (type !== 'e' || !tpls.length)
        ) {
            tpls.push(readTuples(r, child, path, code, host));
        } else throw invalid(path, `Unexpected <${child.name}> in <${type}>`, code);
    });
    if (type === 'b') {
        const v = attr('v', parseXmlBoolean);
        if (v === undefined) throw invalid(path, 'Missing v on <b>', code);
        return { ...common, type, v };
    }
    if (type === 'd') {
        const v = attr('v', dateTime);
        if (v === undefined) throw invalid(path, 'Missing v on <d>', code);
        return { ...common, type, v };
    }
    const color = (v: string) => parseHexRgb(v, path, type, code);
    const format = {
        in: attr('in', uint),
        bc: attr('bc', tupleCache ? xmlToken(color) : color),
        fc: attr('fc', tupleCache ? xmlToken(color) : color),
        i: attr('i', boolean),
        un: attr('un', boolean),
        st: attr('st', boolean),
        b: attr('b', boolean),
        tpls,
    };
    if (type === 'm') {
        if (tag.attr('v') !== undefined) throw invalid(path, 'Unexpected v on <m>', code);
        return { ...common, ...format, type };
    }
    if (type === 'n') {
        const v = attr('v', tupleCache ? parseUnrestrictedXmlDouble : parseXmlDouble);
        if (v === undefined) throw invalid(path, 'Missing v on <n>', code);
        return { ...common, ...format, type, v };
    }
    if (type === 's' || type === 'e')
        return { ...common, ...format, type, v: requiredText(tag, 'v', path, code) };
    throw invalid(path, `Unexpected pivot cache item <${type}>`, code);
}

export function readTuples(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: PivotCacheErrorCode,
    host?: 'tupleCache',
) {
    const tupleCache = host === 'tupleCache';
    const uint = tupleCache ? cacheUint : parseUnsignedInt;
    const c = optionalAttr(tag, path, code)('c', uint);
    let alternate = false;
    const tpl: PivotSharedItemFormatting['tpls'][number]['tpl'][number][] = [];
    r.readChildren((child) => {
        if (tupleCache && child.namespace === MC_NS && child.name === 'AlternateContent')
            alternate = true;
        if (!isSpreadsheetNs(child.namespace)) return;
        if (tupleCache && child.namespace !== tag.namespace)
            throw invalid(path, 'Mixed tuple namespaces', code);
        if (child.name !== 'tpl') throw invalid(path, 'Expected <tpl> in <tpls>', code);
        const attr = optionalAttr(child, path, code);
        const item = attr('item', uint);
        if (item === undefined) throw invalid(path, 'Missing item on <tpl>', code);
        const fld = attr('fld', uint);
        const hier = attr('hier', uint);
        if (tupleCache && fld !== undefined && hier !== undefined)
            throw invalid(path, 'Conflicting fld and hier on <tpl>', code);
        tpl.push({ fld, hier, item });
        if (tupleCache) readTupleLeaf(r, child, path);
        else readLeaf(r, child, path, code);
    });
    if (!tpl.length && !alternate) throw invalid(path, `Empty <${tag.name}>`, code);
    return { c, tpl };
}
