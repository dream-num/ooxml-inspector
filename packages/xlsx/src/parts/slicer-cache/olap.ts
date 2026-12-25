import type { XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15, isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { MC_NS } from '../shared/mce.js';
import { oneOf, xmlToken } from '../shared/pivot-attributes.js';
import type { SlicerReader } from '../shared/slicer-reader.js';
import type {
    OlapSlicerCache,
    OlapSlicerCacheLevel,
    OlapSlicerCacheMember,
    SlicerCacheCrossFilter,
    SlicerCacheHideItemsWithNoDataExtension,
    SlicerCachePivotTablesExtension,
} from './model.js';

const unsigned = xmlToken((v) => (/^-0+$/.test(v) ? 0 : parseUnsignedInt(v)));
const boolean = xmlToken(parseXmlBoolean);
const order = oneOf('natural', 'ascending', 'descending');

function requiredUint(reader: SlicerReader, tag: XmlStartTag, key: string) {
    return reader.attr(tag, key, unsigned) ?? reader.invalid(`Missing ${key} on <${tag.name}>`);
}

function requiredString(reader: SlicerReader, tag: XmlStartTag, key: string) {
    return reader.text(tag, key) ?? reader.invalid(`Missing ${key} on <${tag.name}>`);
}

export function readCrossFilter(
    reader: SlicerReader,
    tag: XmlStartTag,
): SlicerCacheCrossFilter | undefined {
    return reader.attr(
        tag,
        'crossFilter',
        oneOf('none', 'showItemsWithDataAtTop', 'showItemsWithNoData'),
    );
}

export function isAlternate(tag: XmlStartTag) {
    return tag.namespace === MC_NS && tag.name === 'AlternateContent';
}

// 非常规替代分支留在 XML Tree，不按客户端能力选择或拼接列表。
function children(
    reader: SlicerReader,
    visit: (child: XmlStartTag, alternateBefore: boolean) => void,
) {
    let alternate = false;
    reader.r.readChildren((child) => {
        if (isAlternate(child)) alternate = true;
        else if (
            !child.namespace ||
            child.namespace === MC_NS ||
            child.namespace === X14 ||
            child.namespace === X15 ||
            isSpreadsheetNs(child.namespace)
        ) {
            visit(child, alternate);
            alternate = false;
        }
    });
    return alternate;
}

function list<T>(
    reader: SlicerReader,
    name: string,
    read: (child: XmlStartTag) => T,
    optional = false,
    namespace = X14,
): readonly T[] {
    const items: T[] = [];
    const alternate = children(reader, (child) => {
        if (child.namespace !== namespace || child.name !== name)
            reader.invalid(`Expected <${name}>`);
        items.push(read(child));
    });
    if (!items.length && !optional && !alternate) reader.invalid(`Missing <${name}>`);
    return items;
}

function leaf(reader: SlicerReader) {
    children(reader, (child) => reader.invalid(`Unexpected nested <${child.name}>`));
}

function member(reader: SlicerReader, tag: XmlStartTag): OlapSlicerCacheMember {
    const n = requiredString(reader, tag, 'n');
    const p = list(
        reader,
        'p',
        (parent) => {
            const name = requiredString(reader, parent, 'n');
            leaf(reader);
            return { n: name };
        },
        true,
    );
    return { n, p };
}

function readLevel(reader: SlicerReader, tag: XmlStartTag): OlapSlicerCacheLevel {
    const uniqueName = requiredString(reader, tag, 'uniqueName');
    const sourceCaption = reader.text(tag, 'sourceCaption');
    const count = requiredUint(reader, tag, 'count');
    const sortOrder = reader.attr(tag, 'sortOrder', order);
    const crossFilter = readCrossFilter(reader, tag);
    let ranges: OlapSlicerCacheLevel['ranges'];
    children(reader, (child) => {
        if (ranges || child.namespace !== X14 || child.name !== 'ranges')
            reader.invalid('Unexpected OLAP level child');
        ranges = list(
            reader,
            'range',
            (range) => {
                const startItem = requiredUint(reader, range, 'startItem');
                const i = list(reader, 'i', (item) => {
                    const nd = reader.attr(item, 'nd', boolean);
                    if (nd !== undefined && crossFilter === 'none')
                        reader.invalid('Unexpected nd with crossFilter="none"');
                    const c = reader.text(item, 'c');
                    return { ...member(reader, item), c, nd };
                });
                return { startItem, i };
            },
            true,
        );
    });
    return { uniqueName, sourceCaption, count, sortOrder, crossFilter, ranges };
}

export function readOlap(reader: SlicerReader, tag: XmlStartTag): OlapSlicerCache {
    const pivotCacheId = requiredUint(reader, tag, 'pivotCacheId');
    let levels: OlapSlicerCache['levels'];
    let selections: OlapSlicerCache['selections'];
    let extLst: OlapSlicerCache['extLst'] | undefined;
    // 仅当前空位的替代分支可能包含缺项，不能跨过已读取的同级声明。
    const trailingAlternate = children(reader, (child, alternateBefore) => {
        if (child.namespace !== X14 || extLst) reader.invalid('Unexpected OLAP cache child');
        if (child.name === 'levels' && !levels && !selections) {
            levels = {
                count: reader.attr(child, 'count', unsigned),
                items: list(reader, 'level', (item) => readLevel(reader, item)),
            };
        } else if (child.name === 'selections' && !selections) {
            if (!levels && !alternateBefore) reader.invalid('Missing OLAP levels');
            selections = {
                count: reader.attr(child, 'count', unsigned),
                items: list(reader, 'selection', (item) => member(reader, item)),
            };
        } else if (child.name === 'extLst') {
            if (!selections && !alternateBefore) reader.invalid('Missing OLAP selections');
            extLst = reader.readExtensions();
        } else reader.invalid('Unexpected or out-of-order OLAP cache child');
    });
    if (!selections && !extLst && !trailingAlternate) reader.invalid('Missing OLAP selections');
    return { type: 'olap', pivotCacheId, levels, selections, extLst: extLst ?? [] };
}

export function readHidden(
    reader: SlicerReader,
    tag: XmlStartTag,
    uri: string,
): SlicerCacheHideItemsWithNoDataExtension {
    const count = reader.attr(tag, 'count', unsigned);
    const items = list(
        reader,
        'slicerCacheOlapLevelName',
        (item) => {
            const uniqueName = requiredString(reader, item, 'uniqueName');
            const count = requiredUint(reader, item, 'count');
            leaf(reader);
            return { uniqueName, count };
        },
        true,
        X15,
    );
    return { type: 'slicerCacheHideItemsWithNoData', uri, count, items };
}

export function readAdditionalTables(
    reader: SlicerReader,
    uri: string,
): SlicerCachePivotTablesExtension {
    // 非工作表透视表的 tabId 仍需写出，但不参与名称去重。
    const seen = new Set<string>();
    const pivotTables = list(reader, 'pivotTable', (item) => {
        const tabId = requiredUint(reader, item, 'tabId');
        const name = requiredString(reader, item, 'name');
        if (seen.has(name)) reader.invalid('Duplicate non-worksheet PivotTable');
        seen.add(name);
        leaf(reader);
        return { tabId, name };
    });
    return { type: 'slicerCachePivotTables', uri, pivotTables };
}
