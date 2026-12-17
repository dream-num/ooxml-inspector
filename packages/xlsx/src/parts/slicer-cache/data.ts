import type { XmlStartTag } from '@ooxml-inspector/xml';
import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { SlicerReader } from '../shared/slicer-reader.js';
import type {
    SlicerCacheCrossFilter,
    SlicerCacheDefinitionPart,
    TabularSlicerCache,
} from './model.js';

function crossFilter(reader: SlicerReader, tag: XmlStartTag): SlicerCacheCrossFilter | undefined {
    return reader.attr(tag, 'crossFilter', (v) =>
        v === 'none' || v === 'showItemsWithDataAtTop' || v === 'showItemsWithNoData'
            ? v
            : undefined,
    );
}

export function sortOptions(reader: SlicerReader, tag: XmlStartTag) {
    const sortOrder = reader.attr<'ascending' | 'descending'>(tag, 'sortOrder', (v) =>
        v === 'ascending' || v === 'descending' ? v : undefined,
    );
    return {
        sortOrder,
        customListSort: reader.bool(tag, 'customListSort'),
        crossFilter: crossFilter(reader, tag),
    };
}

export function readData(reader: SlicerReader): NonNullable<SlicerCacheDefinitionPart['data']> {
    let data: SlicerCacheDefinitionPart['data'];
    reader.r.readChildren((tag) => {
        if (data || tag.namespace !== X14) reader.invalid('Expected one slicer cache data source');
        if (tag.name === 'tabular')
            data = tabular(reader, tag, reader.requiredUint(tag, 'pivotCacheId'));
        else if (tag.name === 'olap') data = { type: 'olap' };
        else reader.invalid('Expected tabular or olap');
    });
    return data ?? reader.invalid('Missing slicer cache data source');
}

function tabular(reader: SlicerReader, tag: XmlStartTag, pivotCacheId: number): TabularSlicerCache {
    const sort = sortOptions(reader, tag);
    const showMissing = reader.bool(tag, 'showMissing');
    let items: TabularSlicerCache['items'];
    let extLst: TabularSlicerCache['extLst'] | undefined;
    reader.r.readChildren((child) => {
        if (child.namespace !== X14 || extLst) reader.invalid('Unexpected tabular child');
        if (child.name === 'items' && !items) {
            const count = reader.uint(child, 'count');
            const i = reader.leafList('i', (item) => {
                const nd = reader.bool(item, 'nd');
                if (nd !== undefined && sort.crossFilter === 'none')
                    reader.invalid('Unexpected nd with crossFilter="none"');
                return { x: reader.requiredUint(item, 'x'), s: reader.bool(item, 's'), nd };
            });
            items = { count, i };
        } else if (child.name === 'extLst')
            extLst = readExtLst(reader.r, isSpreadsheetNs, reader.code, reader.path);
        else reader.invalid('Unexpected tabular child');
    });
    return { type: 'tabular', pivotCacheId, ...sort, showMissing, items, extLst: extLst ?? [] };
}
