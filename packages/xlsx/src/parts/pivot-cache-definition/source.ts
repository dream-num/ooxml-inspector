import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import {
    invalid,
    optionalAttr,
    readLeaf,
    relationshipId,
    requiredText,
} from '../shared/pivot-cache-attributes.js';

/**
 * 透视缓存来源（ECMA-376 Part 1 §18.10.1.7、§18.10.1.95）。
 * @public
 */
export interface PivotCacheSource {
    readonly type: 'worksheet' | 'external' | 'consolidation' | 'scenario';
    readonly connectionId: number | undefined;
    readonly worksheetSource:
        | {
              readonly ref: string | undefined;
              readonly name: string | undefined;
              readonly sheet: string | undefined;
              readonly rId: string | undefined;
          }
        | undefined;
    readonly consolidation: PivotConsolidation | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 合并计算来源（ECMA-376 Part 1 §18.10.1.20）。各容器的 count 均取自文件。
 * @public
 */
export interface PivotConsolidation {
    readonly autoPage: boolean | undefined;
    readonly pages:
        | {
              readonly count: number | undefined;
              readonly fields: readonly PivotConsolidationPage[];
          }
        | undefined;
    readonly rangeSets: {
        readonly count: number | undefined;
        readonly ranges: readonly PivotRangeSet[];
    };
}

/**
 * 合并计算的单个页字段（§18.10.1.61），保留重复的页项名称。
 * @public
 */
export interface PivotConsolidationPage {
    readonly count: number | undefined;
    readonly items: readonly { readonly name: string }[];
}

/**
 * 合并来源区域（§18.10.1.79）。i1 至 i4 分别引用第 1 至第 4 个页字段中的项目。
 * @public
 */
export interface PivotRangeSet {
    readonly ref: string | undefined;
    readonly name: string | undefined;
    readonly sheet: string | undefined;
    readonly rId: string | undefined;
    readonly i1: number | undefined;
    readonly i2: number | undefined;
    readonly i3: number | undefined;
    readonly i4: number | undefined;
}

// Excel 重存时会去掉 A1 引用中的绝对标记。校验副本，模型仍保留原文。
function validSourceRef(ref: string): boolean {
    if (!ref.includes('$')) return parseCellRange(ref) !== undefined;
    const relative = ref.replace(/(^|:)\$?([a-zA-Z]+)\$?(\d+)(?=:|$)/g, '$1$2$3');
    return parseCellRange(relative) !== undefined;
}

function readLocation(tag: XmlStartTag, path: string) {
    const attr = optionalAttr(tag, path);
    const ref = tag.attr('ref');
    if (ref !== undefined && !validSourceRef(ref))
        throw invalid(path, `Invalid ref on <${tag.name}>`);
    return {
        ref,
        name: attr('name', decodeXstring),
        sheet: attr('sheet', decodeXstring),
        rId: relationshipId(tag, path),
    };
}

function uint(raw: string) {
    const value = trimXmlWs(raw);
    return value === value.trim() ? parseUnsignedInt(value) : undefined;
}

function readPage(r: XmlReader, tag: XmlStartTag, path: string): PivotConsolidationPage {
    const count = optionalAttr(tag, path)('count', uint);
    const items: { readonly name: string }[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'pageItem') throw invalid(path, 'Expected <pageItem> in <page>');
        items.push({ name: requiredText(child, 'name', path) });
        readLeaf(r, child, path);
    });
    return { count, items };
}

function readPages(r: XmlReader, tag: XmlStartTag, path: string) {
    const count = optionalAttr(tag, path)('count', uint);
    const fields: PivotConsolidationPage[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'page') throw invalid(path, 'Expected <page> in <pages>');
        if (fields.length === 4) throw invalid(path, 'Too many <page> elements');
        fields.push(readPage(r, child, path));
    });
    if (!fields.length) throw invalid(path, 'Missing <page> in <pages>');
    return { count, fields };
}

function readRangeSets(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
): PivotConsolidation['rangeSets'] {
    const count = optionalAttr(tag, path)('count', uint);
    const ranges: PivotRangeSet[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'rangeSet') throw invalid(path, 'Expected <rangeSet> in <rangeSets>');
        const location = readLocation(child, path);
        if (location.name !== undefined && location.ref !== undefined)
            throw invalid(path, 'Conflicting name and ref on <rangeSet>');
        const attr = optionalAttr(child, path);
        ranges.push({
            ...location,
            i1: attr('i1', uint),
            i2: attr('i2', uint),
            i3: attr('i3', uint),
            i4: attr('i4', uint),
        });
        readLeaf(r, child, path);
    });
    if (!ranges.length) throw invalid(path, 'Missing <rangeSet> in <rangeSets>');
    return { count, ranges };
}

function readConsolidation(r: XmlReader, tag: XmlStartTag, path: string): PivotConsolidation {
    const autoPage = optionalAttr(tag, path)('autoPage', (raw) => {
        const value = trimXmlWs(raw);
        return value === value.trim() ? parseXmlBoolean(value) : undefined;
    });
    let pages: PivotConsolidation['pages'];
    let rangeSets: PivotConsolidation['rangeSets'] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name === 'pages' && !pages && !rangeSets) pages = readPages(r, child, path);
        else if (child.name === 'rangeSets' && !rangeSets)
            rangeSets = readRangeSets(r, child, path);
        else throw invalid(path, `Unexpected <${child.name}> in <consolidation>`);
    });
    if (!rangeSets) throw invalid(path, 'Missing <rangeSets> in <consolidation>');
    return { autoPage, pages, rangeSets };
}

export function readSource(r: XmlReader, tag: XmlStartTag, path: string): PivotCacheSource {
    const type = tag.attr('type');
    if (
        type !== 'worksheet' &&
        type !== 'external' &&
        type !== 'consolidation' &&
        type !== 'scenario'
    ) {
        throw invalid(path, 'Missing or invalid type on <cacheSource>');
    }
    const connectionId = optionalAttr(tag, path)('connectionId', parseUnsignedInt);
    let worksheetSource: PivotCacheSource['worksheetSource'];
    let consolidation: PivotConsolidation | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let seen = false;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (seen) throw invalid(path, 'Multiple children in <cacheSource>');
        seen = true;
        if (child.name === 'worksheetSource') {
            worksheetSource = readLocation(child, path);
            readLeaf(r, child, path);
        } else if (child.name === 'consolidation') {
            if (type !== 'consolidation')
                throw invalid(path, `Unexpected <consolidation> for cache source type ${type}`);
            consolidation = readConsolidation(r, child, path);
        } else if (child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PIVOT_CACHE_DEFINITION', path);
        } else {
            throw invalid(path, `Unexpected <${child.name}> in <cacheSource>`);
        }
    });
    // MS-OI29500 §2.1.743 要求合并计算来源声明对应的子元素。
    if (type === 'consolidation' && !consolidation)
        throw invalid(path, 'Missing <consolidation> in <cacheSource>');
    return { type, connectionId, worksheetSource, consolidation, extLst };
}
