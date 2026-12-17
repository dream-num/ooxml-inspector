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
import {
    dateTime,
    invalid,
    optionalAttr,
    readLeaf,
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

export function readPivotItem(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: PivotCacheErrorCode,
): PivotSharedItem {
    const attr = optionalAttr(tag, path, code);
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
            x.push({ v: optionalAttr(child, path, code)('v', parseSignedInt) });
            readLeaf(r, child, path, code);
        } else if (
            child.name === 'tpls' &&
            type !== 'b' &&
            type !== 'd' &&
            !x.length &&
            (type !== 'e' || !tpls.length)
        ) {
            tpls.push(readTuples(r, child, path, code));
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
        if (tag.attr('v') !== undefined) throw invalid(path, 'Unexpected v on <m>', code);
        return { ...common, ...format, type };
    }
    if (type === 'n') {
        const v = attr('v', parseXmlDouble);
        if (v === undefined) throw invalid(path, 'Missing v on <n>', code);
        return { ...common, ...format, type, v };
    }
    if (type === 's' || type === 'e')
        return { ...common, ...format, type, v: requiredText(tag, 'v', path, code) };
    throw invalid(path, `Unexpected pivot cache item <${type}>`, code);
}

function readTuples(r: XmlReader, tag: XmlStartTag, path: string, code: PivotCacheErrorCode) {
    const c = optionalAttr(tag, path, code)('c', parseUnsignedInt);
    const tpl: PivotSharedItemFormatting['tpls'][number]['tpl'][number][] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'tpl') throw invalid(path, 'Expected <tpl> in <tpls>', code);
        const attr = optionalAttr(child, path, code);
        const item = attr('item', parseUnsignedInt);
        if (item === undefined) throw invalid(path, 'Missing item on <tpl>', code);
        tpl.push({
            fld: attr('fld', parseUnsignedInt),
            hier: attr('hier', parseUnsignedInt),
            item,
        });
        readLeaf(r, child, path, code);
    });
    if (!tpl.length) throw invalid(path, 'Empty <tpls>', code);
    return { c, tpl };
}
