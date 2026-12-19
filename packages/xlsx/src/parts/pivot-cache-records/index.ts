import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { invalid, optionalAttr, readLeaf } from '../shared/pivot-cache-attributes.js';
import { readPivotItem } from '../shared/pivot-item.js';
import type { PivotSharedItem } from '../shared/pivot-item.js';

const code = 'INVALID_PIVOT_CACHE_RECORDS';

/**
 * 透视缓存记录（ECMA-376 Part 1 §18.10.1.68）。count 为文件声明值。
 * @public
 */
export interface PivotCacheRecordsPart extends XmlPartModel {
    readonly count: number | undefined;
    readonly records: readonly PivotCacheRecord[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 一条 r 记录，按 XML 顺序保留字段项（§18.10.1.77）。
 * @public
 */
export interface PivotCacheRecord {
    readonly items: readonly PivotCacheRecordItem[];
}

/**
 * 内联值或共享项索引。直接位于 r 下的 x 使用 CT_Index（§18.10.1.97）。
 * @public
 */
export type PivotCacheRecordItem = PivotSharedItem | { readonly type: 'x'; readonly v: number };

function readRecord(r: XmlReader, path: string): PivotCacheRecord {
    const items: PivotCacheRecordItem[] = [];
    r.readChildren((tag) => {
        if (!isSpreadsheetNs(tag.namespace)) return;
        if (tag.name !== 'x') {
            items.push(readPivotItem(r, tag, path, code));
            return;
        }
        const v = optionalAttr(tag, path, code)('v', parseUnsignedInt);
        if (v === undefined) throw invalid(path, 'Missing v on <x>', code);
        readLeaf(r, tag, path, code);
        items.push({ type: 'x', v });
    });
    if (!items.length) throw invalid(path, 'Empty <r>', code);
    return { items };
}

export function parsePivotCacheRecordsPart(part: Part): PivotCacheRecordsPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'pivotCacheRecords'))
            throw invalid(path, 'Expected <pivotCacheRecords>', code);
        const count = optionalAttr(root, path, code)('count', parseUnsignedInt);
        let extLst: readonly UnknownExtension[] | undefined;
        const records: PivotCacheRecord[] = [];
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) return;
            if (extLst) throw invalid(path, 'Unexpected element after <extLst>', code);
            if (child.name === 'r') records.push(readRecord(r, path));
            else if (child.name === 'extLst') extLst = readExtLst(r, isSpreadsheetNs, code, path);
            else throw invalid(path, `Unexpected <${child.name}> in <pivotCacheRecords>`, code);
        });
        return {
            path,
            rawPart: part,
            diagnostics: EMPTY_DIAGNOSTICS,
            xmlDocument: createLazyXmlDocument(bytes),
            count,
            records,
            extLst: extLst ?? [],
        };
    });
}
