import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15 } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { SlicerReader } from '../shared/slicer-reader.js';
import { readData, readSortOptions } from './data.js';
import type {
    SlicerCacheDefinitionPart,
    SlicerCacheExtension,
    TableSlicerCacheExtension,
} from './model.js';
import { isAlternate, readAdditionalTables, readHidden } from './olap.js';

function readPivotTables(reader: SlicerReader) {
    return reader.leafList('pivotTable', (tag) => ({
        tabId: reader.requiredUint(tag, 'tabId'),
        name: reader.requiredText(tag, 'name'),
    }));
}

function readTableSlicerCache(
    reader: SlicerReader,
    tag: XmlStartTag,
    uri: string,
): TableSlicerCacheExtension {
    const tableId = reader.requiredUint(tag, 'tableId');
    const column = reader.requiredUint(tag, 'column');
    const sort = readSortOptions(reader, tag);
    let extLst: TableSlicerCacheExtension['extLst'] | undefined;
    reader.r.readChildren((child) => {
        if (extLst || child.namespace !== X15 || child.name !== 'extLst')
            reader.invalid('Unexpected tableSlicerCache child');
        extLst = reader.readExtensions();
    });
    return { type: 'tableSlicerCache', uri, tableId, column, ...sort, extLst: extLst ?? [] };
}

function readExtension(
    reader: SlicerReader,
    uri: string | undefined,
): SlicerCacheExtension | null | undefined {
    if (uri === undefined) return;
    switch (uri.toUpperCase()) {
        case '{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}':
            return payload(reader, 'tableSlicerCache', (tag) =>
                readTableSlicerCache(reader, tag, uri),
            );
        case '{470722E0-AACD-4C17-9CDC-17EF765DBC7E}':
            return payload(reader, 'slicerCacheHideItemsWithNoData', (tag) =>
                readHidden(reader, tag, uri),
            );
        case '{03082B11-2C62-411C-B77F-237D8FCFBE4C}':
            return payload(reader, 'slicerCachePivotTables', () =>
                readAdditionalTables(reader, uri),
            );
    }
}

function payload(
    reader: SlicerReader,
    name: Exclude<SlicerCacheExtension['type'], 'unknown'>,
    read: (tag: XmlStartTag) => SlicerCacheExtension,
): SlicerCacheExtension | null {
    let result: SlicerCacheExtension | undefined;
    let alternate = false;
    reader.r.readChildren((tag) => {
        if (isAlternate(tag)) {
            alternate = true;
            return;
        }
        if (result || tag.namespace !== X15 || tag.name !== name)
            reader.invalid(`Expected one x15:${name}`);
        result = read(tag);
    });
    if (result) return result;
    if (alternate) return null;
    reader.invalid(`Missing x15:${name}`);
}

export function parseSlicerCachePart(part: Part): SlicerCacheDefinitionPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const reader = new SlicerReader(r, path, 'INVALID_SLICER_CACHE');
        const root = r.readRoot();
        if (root.namespace !== X14 || root.name !== 'slicerCacheDefinition')
            reader.invalid('Expected x14:slicerCacheDefinition');
        const name = reader.requiredText(root, 'name');
        const sourceName = reader.requiredText(root, 'sourceName');
        const uid = reader.uid(root);
        let tables: SlicerCacheDefinitionPart['pivotTables'] | undefined;
        let hasData = false;
        let data: SlicerCacheDefinitionPart['data'];
        let extLst: SlicerCacheDefinitionPart['extLst'] | undefined;
        r.readChildren((tag) => {
            if (isAlternate(tag)) return;
            if (tag.namespace !== X14 || extLst)
                reader.invalid('Unexpected slicerCacheDefinition child');
            if (tag.name === 'pivotTables' && !tables && !hasData) tables = readPivotTables(reader);
            else if (tag.name === 'data' && !hasData) {
                hasData = true;
                data = readData(reader);
            } else if (tag.name === 'extLst')
                extLst = reader.readExtensions((uri) => readExtension(reader, uri));
            else reader.invalid('Unexpected or out-of-order slicerCacheDefinition child');
        });
        return {
            ...createXmlPartBase(part, bytes),
            name,
            sourceName,
            uid,
            pivotTables: tables ?? [],
            data,
            extLst: extLst ?? [],
        };
    });
}
