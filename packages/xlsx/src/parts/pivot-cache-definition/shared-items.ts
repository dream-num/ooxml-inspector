import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
} from '../../common/xml-attr.js';
import { parseHexRgb } from '../styles/color.js';
import { dateTime, invalid, optionalAttr, readLeaf, requiredText } from './attributes.js';

/**
 * 字段共享项及文件声明的统计值（ECMA-376 Part 1 §18.10.1.90）。
 * @public
 */
export interface PivotSharedItems {
    readonly count: number | undefined;
    readonly containsSemiMixedTypes: boolean | undefined;
    readonly containsNonDate: boolean | undefined;
    readonly containsDate: boolean | undefined;
    readonly containsString: boolean | undefined;
    readonly containsBlank: boolean | undefined;
    readonly containsMixedTypes: boolean | undefined;
    readonly containsNumber: boolean | undefined;
    readonly containsInteger: boolean | undefined;
    readonly longText: boolean | undefined;
    readonly minValue: number | undefined;
    readonly maxValue: number | undefined;
    readonly minDate: string | undefined;
    readonly maxDate: string | undefined;
    readonly items: readonly PivotSharedItem[];
}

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

export function readSharedItems(r: XmlReader, tag: XmlStartTag, path: string): PivotSharedItems {
    const attr = optionalAttr(tag, path);
    const items: PivotSharedItem[] = [];
    const shared = {
        count: attr('count', parseUnsignedInt),
        containsSemiMixedTypes: attr('containsSemiMixedTypes', parseXmlBoolean),
        containsNonDate: attr('containsNonDate', parseXmlBoolean),
        containsDate: attr('containsDate', parseXmlBoolean),
        containsString: attr('containsString', parseXmlBoolean),
        containsBlank: attr('containsBlank', parseXmlBoolean),
        containsMixedTypes: attr('containsMixedTypes', parseXmlBoolean),
        containsNumber: attr('containsNumber', parseXmlBoolean),
        containsInteger: attr('containsInteger', parseXmlBoolean),
        longText: attr('longText', parseXmlBoolean),
        minValue: attr('minValue', parseXmlDouble),
        maxValue: attr('maxValue', parseXmlDouble),
        minDate: attr('minDate', dateTime),
        maxDate: attr('maxDate', dateTime),
        items,
    };
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace)) items.push(readItem(r, child, path));
    });
    return shared;
}

function readItem(r: XmlReader, tag: XmlStartTag, path: string): PivotSharedItem {
    const attr = optionalAttr(tag, path);
    const type = tag.name;
    const x: { v: number | undefined }[] = [];
    const tpls: PivotSharedItemFormatting['tpls'][number][] = [];
    const common = {
        u: attr('u', parseXmlBoolean),
        f: attr('f', parseXmlBoolean),
        c: attr('c', decodeXstring),
        cp: attr('cp', parseUnsignedInt),
        x,
    };
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name === 'x') {
            x.push({ v: optionalAttr(child, path)('v', parseSignedInt) });
            readLeaf(r, child, path);
        } else if (
            child.name === 'tpls' &&
            type !== 'b' &&
            type !== 'd' &&
            !x.length &&
            (type !== 'e' || !tpls.length)
        ) {
            tpls.push(readTuples(r, child, path));
        } else throw invalid(path, `Unexpected <${child.name}> in <${type}>`);
    });
    if (type === 'b') {
        const v = attr('v', parseXmlBoolean);
        if (v === undefined) throw invalid(path, 'Missing v on <b>');
        return { ...common, type, v };
    }
    if (type === 'd') {
        const v = attr('v', dateTime);
        if (v === undefined) throw invalid(path, 'Missing v on <d>');
        return { ...common, type, v };
    }
    const color = (v: string) => parseHexRgb(v, path, type, 'INVALID_PIVOT_CACHE_DEFINITION');
    const format = {
        in: attr('in', parseUnsignedInt),
        bc: attr('bc', color),
        fc: attr('fc', color),
        i: attr('i', parseXmlBoolean),
        un: attr('un', parseXmlBoolean),
        st: attr('st', parseXmlBoolean),
        b: attr('b', parseXmlBoolean),
        tpls,
    };
    if (type === 'm') {
        if (tag.attr('v') !== undefined) throw invalid(path, 'Unexpected v on <m>');
        return { ...common, ...format, type };
    }
    if (type === 'n') {
        const v = attr('v', parseXmlDouble);
        if (v === undefined) throw invalid(path, 'Missing v on <n>');
        return { ...common, ...format, type, v };
    }
    if (type === 's' || type === 'e')
        return { ...common, ...format, type, v: requiredText(tag, 'v', path) };
    throw invalid(path, `Unexpected <${type}> in <sharedItems>`);
}

function readTuples(r: XmlReader, tag: XmlStartTag, path: string) {
    const c = optionalAttr(tag, path)('c', parseUnsignedInt);
    const tpl: PivotSharedItemFormatting['tpls'][number]['tpl'][number][] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'tpl') throw invalid(path, 'Expected <tpl> in <tpls>');
        const attr = optionalAttr(child, path);
        const item = attr('item', parseUnsignedInt);
        if (item === undefined) throw invalid(path, 'Missing item on <tpl>');
        tpl.push({
            fld: attr('fld', parseUnsignedInt),
            hier: attr('hier', parseUnsignedInt),
            item,
        });
        readLeaf(r, child, path);
    });
    if (!tpl.length) throw invalid(path, 'Empty <tpls>');
    return { c, tpl };
}
