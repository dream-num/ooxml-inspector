import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15, isSpreadsheetNs } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import { SlicerReader } from '../shared/slicer-reader.js';
import { readData, sortOptions } from './data.js';
import type {
    SlicerCacheDefinitionPart,
    SlicerCacheExtension,
    TableSlicerCacheExtension,
} from './model.js';

function pivotTables(reader: SlicerReader) {
    return reader.leafList('pivotTable', (tag) => ({
        tabId: reader.requiredUint(tag, 'tabId'),
        name: reader.requiredText(tag, 'name'),
    }));
}

function table(reader: SlicerReader, tag: XmlStartTag, uri: string): TableSlicerCacheExtension {
    const tableId = reader.requiredUint(tag, 'tableId');
    const column = reader.requiredUint(tag, 'column');
    const sort = sortOptions(reader, tag);
    let extLst: TableSlicerCacheExtension['extLst'] | undefined;
    reader.r.readChildren((child) => {
        if (extLst || child.namespace !== X15 || child.name !== 'extLst')
            reader.invalid('Unexpected tableSlicerCache child');
        extLst = readExtLst(reader.r, isSpreadsheetNs, reader.code, reader.path);
    });
    return { type: 'tableSlicerCache', uri, tableId, column, ...sort, extLst: extLst ?? [] };
}

function extension(
    reader: SlicerReader,
    uri: string | undefined,
): SlicerCacheExtension | undefined {
    if (uri?.toUpperCase() !== '{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}') return;
    return readExtensionChild(
        reader.r,
        X15,
        'tableSlicerCache',
        reader.path,
        (tag) => table(reader, tag, uri),
        reader.code,
    );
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
        let data: SlicerCacheDefinitionPart['data'];
        let extLst: SlicerCacheDefinitionPart['extLst'] | undefined;
        r.readChildren((tag) => {
            if (tag.namespace !== X14 || extLst)
                reader.invalid('Unexpected slicerCacheDefinition child');
            if (tag.name === 'pivotTables' && !tables && !data) tables = pivotTables(reader);
            else if (tag.name === 'data' && !data) data = readData(reader);
            else if (tag.name === 'extLst')
                extLst = readExtLst(r, isSpreadsheetNs, reader.code, path, (_r, _tag, uri) =>
                    extension(reader, uri),
                );
            else reader.invalid('Unexpected or out-of-order slicerCacheDefinition child');
        });
        return {
            path,
            rawPart: part,
            xmlDocument: createLazyXmlDocument(bytes),
            name,
            sourceName,
            uid,
            pivotTables: tables ?? [],
            data,
            extLst: extLst ?? [],
        };
    });
}
