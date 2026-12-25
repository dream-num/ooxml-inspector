import type { XmlStartTag } from '@ooxml-inspector/xml';
import { X14 } from '../../common/namespace.js';
import { parseXmlBoolean } from '../../common/xml-attr.js';
import { xmlToken } from '../shared/pivot-attributes.js';
import type { SlicerReader } from '../shared/slicer-reader.js';
import type { SlicerCacheDefinitionPart, TabularSlicerCache } from './model.js';

import { isAlternate, readCrossFilter, readOlap } from './olap.js';

const boolean = xmlToken(parseXmlBoolean);

export function readSortOptions(reader: SlicerReader, tag: XmlStartTag) {
    const sortOrder = reader.attr<'ascending' | 'descending'>(tag, 'sortOrder', (v) =>
        v === 'ascending' || v === 'descending' ? v : undefined,
    );
    return {
        sortOrder,
        customListSort: reader.bool(tag, 'customListSort'),
        crossFilter: readCrossFilter(reader, tag),
    };
}

export function readData(reader: SlicerReader): SlicerCacheDefinitionPart['data'] {
    let alternate = false;
    let data: SlicerCacheDefinitionPart['data'];
    reader.r.readChildren((tag) => {
        if (isAlternate(tag)) {
            alternate = true;
            return;
        }
        if (data || tag.namespace !== X14) reader.invalid('Expected one slicer cache data source');
        if (tag.name === 'tabular')
            data = readTabular(reader, tag, reader.requiredUint(tag, 'pivotCacheId'));
        else if (tag.name === 'olap') data = readOlap(reader, tag);
        else reader.invalid('Expected tabular or olap');
    });
    if (!data && !alternate) reader.invalid('Missing slicer cache data source');
    return data;
}

function readTabular(
    reader: SlicerReader,
    tag: XmlStartTag,
    pivotCacheId: number,
): TabularSlicerCache {
    const sort = readSortOptions(reader, tag);
    const showMissing = reader.bool(tag, 'showMissing');
    let items: TabularSlicerCache['items'];
    let extLst: TabularSlicerCache['extLst'] | undefined;
    reader.r.readChildren((child) => {
        if (child.namespace !== X14 || extLst) reader.invalid('Unexpected tabular child');
        if (child.name === 'items' && !items) {
            const count = reader.uint(child, 'count');
            const i = reader.leafList('i', (item) => {
                // none 仅裁剪 XML 空白，其他模式（含省略）使用 String.trim()。
                const nd =
                    sort.crossFilter === 'none'
                        ? reader.attr(item, 'nd', boolean)
                        : reader.bool(item, 'nd');
                return { x: reader.requiredUint(item, 'x'), s: reader.bool(item, 's'), nd };
            });
            items = { count, i };
        } else if (child.name === 'extLst') extLst = reader.readExtensions();
        else reader.invalid('Unexpected tabular child');
    });
    return { type: 'tabular', pivotCacheId, ...sort, showMissing, items, extLst: extLst ?? [] };
}
