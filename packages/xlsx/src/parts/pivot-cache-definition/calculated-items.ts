import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, trimXmlWs } from '../../common/xml-attr.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { type PivotArea, readPivotArea } from '../shared/pivot-area.js';
import { invalid, optionalAttr } from '../shared/pivot-cache-attributes.js';

/**
 * 透视缓存中的计算项（ECMA-376 Part 1 §18.10.1.8）。
 * @public
 */
export interface PivotCalculatedItem {
    /** 仅取自计算项自身，省略时不从作用区域推断。 */
    readonly field: number | undefined;
    /** 按 ST_Xstring 解码，保留公式写法。 */
    readonly formula: string | undefined;
    readonly pivotArea: PivotArea;
    readonly extLst: readonly UnknownExtension[];
}

const code = 'INVALID_PIVOT_CACHE_DEFINITION';

function uint(raw: string) {
    const value = trimXmlWs(raw);
    return value === value.trim() ? parseUnsignedInt(value) : undefined;
}

function readCalculatedItem(r: XmlReader, tag: XmlStartTag, path: string): PivotCalculatedItem {
    const attr = optionalAttr(tag, path);
    const field = attr('field', uint);
    const formula = attr('formula', decodeXstring);
    let pivotArea: PivotArea | undefined;
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name === 'pivotArea' && !pivotArea)
            pivotArea = readPivotArea(r, child, path, code);
        else if (child.name === 'extLst' && pivotArea && !extLst)
            extLst = readExtLst(r, isSpreadsheetNs, code, path);
        else throw invalid(path, `Unexpected <${child.name}> in <calculatedItem>`);
    });
    if (!pivotArea) throw invalid(path, 'Missing <pivotArea> in <calculatedItem>');
    return { field, formula, pivotArea, extLst: extLst ?? [] };
}

export function readCalculatedItems(r: XmlReader, tag: XmlStartTag, path: string) {
    const count = optionalAttr(tag, path)('count', uint);
    const items: PivotCalculatedItem[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'calculatedItem')
            throw invalid(path, 'Expected <calculatedItem> in <calculatedItems>');
        items.push(readCalculatedItem(r, child, path));
    });
    if (!items.length) throw invalid(path, 'Missing <calculatedItem> in <calculatedItems>');
    return { count, items };
}
