import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { SPREADSHEET_STRICT_NS, isSpreadsheetNs } from '../../common/namespace.js';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { readExtLst } from './ext-lst.js';
import type { UnknownExtension } from './ext-lst.js';
import { MC_NS } from './mce.js';
import {
    type PivotErrorCode,
    invalid,
    oneOf,
    optional,
    reference,
    required,
    xmlToken,
} from './pivot-attributes.js';

/**
 * 透视表格式、字段自动排序、工作表透视选区或透视缓存计算项的作用区域（ECMA-376 Part 1 §18.3.1.68）。
 * @public
 */
export interface PivotArea {
    readonly field: number | undefined;
    readonly type:
        | 'none'
        | 'normal'
        | 'data'
        | 'all'
        | 'origin'
        | 'button'
        | 'topEnd'
        | 'topRight'
        | undefined;
    readonly dataOnly: boolean | undefined;
    readonly labelOnly: boolean | undefined;
    readonly grandRow: boolean | undefined;
    readonly grandCol: boolean | undefined;
    readonly cacheIndex: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly offset: string | undefined;
    readonly collapsedLevelsAreSubtotals: boolean | undefined;
    readonly axis: 'axisRow' | 'axisCol' | 'axisPage' | 'axisValues' | undefined;
    readonly fieldPosition: number | undefined;
    readonly references:
        | { readonly count: number | undefined; readonly items: readonly PivotAreaReference[] }
        | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 透视区域的字段及项索引（§18.10.2.1）。数据字段保留无符号编码 4294967294。
 * @public
 */
export interface PivotAreaReference {
    readonly field: number | undefined;
    readonly count: number | undefined;
    readonly selected: boolean | undefined;
    readonly byPosition: boolean | undefined;
    readonly relative: boolean | undefined;
    readonly defaultSubtotal: boolean | undefined;
    readonly sumSubtotal: boolean | undefined;
    readonly countASubtotal: boolean | undefined;
    readonly avgSubtotal: boolean | undefined;
    readonly maxSubtotal: boolean | undefined;
    readonly minSubtotal: boolean | undefined;
    readonly productSubtotal: boolean | undefined;
    readonly countSubtotal: boolean | undefined;
    readonly stdDevSubtotal: boolean | undefined;
    readonly stdDevPSubtotal: boolean | undefined;
    readonly varSubtotal: boolean | undefined;
    readonly varPSubtotal: boolean | undefined;
    readonly x: readonly { readonly v: number }[];
    readonly extLst: readonly UnknownExtension[];
}

const areaType = oneOf('none', 'normal', 'data', 'all', 'origin', 'button', 'topEnd', 'topRight');
export const pivotAxis = oneOf('axisRow', 'axisCol', 'axisPage', 'axisValues');

// 工作表选区与其区域使用同一套 XML 词法，不改变报表和缓存的既有读取边界。
export const selectionTokens = {
    unsigned: xmlToken((v) => (/^-0+$/.test(v) ? 0 : parseUnsignedInt(v))),
    signed: xmlToken(parseSignedInt),
    boolean: xmlToken(parseXmlBoolean),
};
const pivotTokens = {
    unsigned: parseUnsignedInt,
    signed: parseSignedInt,
    boolean: parseXmlBoolean,
};

function areaTokens(code: PivotErrorCode) {
    return code === 'INVALID_WORKSHEET' ? selectionTokens : pivotTokens;
}

export function readList<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    itemName: string,
    read: (item: XmlStartTag) => T,
    minOccurs: 0 | 1 = 1,
    code: PivotErrorCode = 'INVALID_PIVOT_TABLE',
) {
    const parent = tag.name;
    const count = optional(tag, path, 'count', areaTokens(code).unsigned, code);
    const items: T[] = [];
    let alternate = false;
    r.readChildren((child) => {
        if (
            code === 'INVALID_WORKSHEET' &&
            child.namespace === MC_NS &&
            child.name === 'AlternateContent'
        ) {
            alternate = true;
            return;
        }
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== itemName)
            throw invalid(path, `Expected <${itemName}> in <${parent}>`, code);
        items.push(read(child));
    });
    if (!alternate && items.length < minOccurs)
        throw invalid(path, `Missing <${itemName}> in <${parent}>`, code);
    return { count, items };
}

function readReference(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: PivotErrorCode,
): PivotAreaReference {
    const tokens = areaTokens(code);
    const bool = (name: string) => optional(tag, path, name, tokens.boolean, code);
    const attrs = {
        field: optional(tag, path, 'field', tokens.unsigned, code),
        count: optional(tag, path, 'count', tokens.unsigned, code),
        selected: bool('selected'),
        byPosition: bool('byPosition'),
        relative: bool('relative'),
        defaultSubtotal: bool('defaultSubtotal'),
        sumSubtotal: bool('sumSubtotal'),
        countASubtotal: bool('countASubtotal'),
        avgSubtotal: bool('avgSubtotal'),
        maxSubtotal: bool('maxSubtotal'),
        minSubtotal: bool('minSubtotal'),
        productSubtotal: bool('productSubtotal'),
        countSubtotal: bool('countSubtotal'),
        stdDevSubtotal: bool('stdDevSubtotal'),
        stdDevPSubtotal: bool('stdDevPSubtotal'),
        varSubtotal: bool('varSubtotal'),
        varPSubtotal: bool('varPSubtotal'),
    };
    const x: { v: number }[] = [];
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (!extLst && child.name === 'x') {
            x.push({ v: required(child, path, 'v', tokens.unsigned, code) });
            r.readChildren((nested) => {
                if (isSpreadsheetNs(nested.namespace))
                    throw invalid(path, `Unexpected <${nested.name}> in <x>`, code);
            });
        } else if (!extLst && child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, code, path);
        } else throw invalid(path, `Unexpected <${child.name}> in <reference>`, code);
    });
    return { ...attrs, x, extLst: extLst ?? [] };
}

export function readPivotArea(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: PivotErrorCode = 'INVALID_PIVOT_TABLE',
): PivotArea {
    const tokens = areaTokens(code);
    const bool = (name: string) => optional(tag, path, name, tokens.boolean, code);
    const attrs = {
        field: optional(tag, path, 'field', tokens.signed, code),
        type: optional(tag, path, 'type', areaType, code),
        dataOnly: bool('dataOnly'),
        labelOnly: bool('labelOnly'),
        grandRow: bool('grandRow'),
        grandCol: bool('grandCol'),
        cacheIndex: bool('cacheIndex'),
        outline: bool('outline'),
        offset: optional(tag, path, 'offset', reference, code),
        collapsedLevelsAreSubtotals: bool('collapsedLevelsAreSubtotals'),
        axis: optional(tag, path, 'axis', pivotAxis, code),
        fieldPosition: optional(tag, path, 'fieldPosition', tokens.unsigned, code),
    };
    if (tag.namespace === SPREADSHEET_STRICT_NS && attrs.type === 'topRight') {
        throw invalid(path, 'Transitional type topRight on Strict <pivotArea>', code);
    }
    // [MS-OI29500] §2.1.641。工作表透视选区缺真机实测，按第 2 级取 XSD 宽口径，不收紧为 fail-fast。
    if (code !== 'INVALID_WORKSHEET') {
        if ((attrs.dataOnly ?? true) && attrs.labelOnly)
            throw invalid(path, 'Conflicting dataOnly and labelOnly on <pivotArea>', code);
        if (attrs.field !== undefined && attrs.field < -2)
            throw invalid(path, 'Invalid field on <pivotArea>', code);
        if (attrs.cacheIndex && attrs.fieldPosition !== undefined && attrs.fieldPosition >= 256)
            throw invalid(path, 'Invalid fieldPosition for cacheIndex on <pivotArea>', code);
    }
    let references: PivotArea['references'];
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (!references && !extLst && child.name === 'references') {
            references = readList(
                r,
                child,
                path,
                'reference',
                (item) => readReference(r, item, path, code),
                1,
                code,
            );
        } else if (!extLst && child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, code, path);
        } else throw invalid(path, `Unexpected <${child.name}> in <pivotArea>`, code);
    });
    return { ...attrs, references, extLst: extLst ?? [] };
}
