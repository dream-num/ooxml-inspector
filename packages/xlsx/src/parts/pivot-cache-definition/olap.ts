import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { type UnknownExtension, readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import { readList } from '../shared/pivot-area.js';
import { required } from '../shared/pivot-attributes.js';
import { invalid, optionalAttr, readLeaf, requiredText } from '../shared/pivot-cache-attributes.js';

const code = 'INVALID_PIVOT_CACHE_DEFINITION';

/**
 * 缓存字段中按原始索引声明的 MDX 唯一名（[MS-XLSX] §2.6.126–127）。
 * @public
 */
export interface X15CachedUniqueNamesExtension {
    readonly type: 'cachedUniqueNames';
    readonly uri: string;
    readonly cachedUniqueName: readonly { readonly index: number; readonly name: string }[];
}

/**
 * 命名集层次（[MS-XLSX] §2.6.22–24）。保留四项开关的省略状态，不据此推导宿主的 set。
 * @public
 */
export interface X14CacheHierarchyExtension {
    readonly type: 'x14CacheHierarchy';
    readonly uri: string;
    readonly flattenHierarchies: boolean | undefined;
    readonly measuresSet: boolean | undefined;
    readonly hierarchizeDistinct: boolean | undefined;
    readonly ignore: boolean | undefined;
    /** 按顺序保留层次索引原值。-2 表示度量层次，-1 表示不使用缓存层次。 */
    readonly setLevels:
        | {
              readonly count: number | undefined;
              readonly items: readonly { readonly hierarchy: number }[];
          }
        | undefined;
}

/**
 * 度量所聚合的列（[MS-XLSX] §2.6.102）。保留有符号索引，包括 -1。
 * @public
 */
export interface X15CacheHierarchyExtension {
    readonly type: 'x15CacheHierarchy';
    readonly uri: string;
    readonly aggregatedColumn: number;
}

/**
 * OLAP 层级中的组（ECMA-376 Part 1 §18.10.1.37、41–42）。成员名称不解引用。
 * @public
 */
export interface PivotLevelGroup {
    readonly name: string;
    readonly uniqueName: string;
    readonly caption: string;
    readonly uniqueParent: string | undefined;
    readonly id: number | undefined;
    readonly groupMembers: {
        readonly count: number | undefined;
        readonly items: readonly {
            readonly uniqueName: string;
            readonly group: boolean | undefined;
        }[];
    };
}

/**
 * OLAP 分组层级（§18.10.1.39），与缓存字段的范围或离散分组分开。
 * @public
 */
export interface PivotGroupLevel {
    readonly uniqueName: string;
    readonly caption: string;
    readonly user: boolean | undefined;
    readonly customRollUp: boolean | undefined;
    readonly groups:
        | { readonly count: number | undefined; readonly items: readonly PivotLevelGroup[] }
        | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 透视缓存层次（§18.10.1.6）。count 表示层级数，fieldsUsage 保留有符号的字段引用。
 * @public
 */
export interface PivotCacheHierarchy {
    readonly uniqueName: string;
    readonly caption: string | undefined;
    readonly count: number;
    readonly measure: boolean | undefined;
    readonly set: boolean | undefined;
    readonly parentSet: number | undefined;
    readonly iconSet: number | undefined;
    readonly attribute: boolean | undefined;
    readonly time: boolean | undefined;
    readonly keyAttribute: boolean | undefined;
    readonly defaultMemberUniqueName: string | undefined;
    readonly allUniqueName: string | undefined;
    readonly allCaption: string | undefined;
    readonly dimensionUniqueName: string | undefined;
    readonly displayFolder: string | undefined;
    readonly measureGroup: string | undefined;
    readonly measures: boolean | undefined;
    readonly oneField: boolean | undefined;
    readonly memberValueDatatype: number | undefined;
    readonly unbalanced: boolean | undefined;
    readonly unbalancedGroup: boolean | undefined;
    readonly hidden: boolean | undefined;
    readonly fieldsUsage:
        | { readonly count: number | undefined; readonly items: readonly { readonly x: number }[] }
        | undefined;
    readonly groupLevels:
        | { readonly count: number | undefined; readonly items: readonly PivotGroupLevel[] }
        | undefined;
    readonly extLst: readonly (
        | UnknownExtension
        | X14CacheHierarchyExtension
        | X15CacheHierarchyExtension
    )[];
}

/**
 * 关键绩效指标及其度量引用（§18.10.1.47）。显式空字符串与省略分开。
 * @public
 */
export interface PivotCacheKpi {
    readonly uniqueName: string;
    readonly caption: string | undefined;
    readonly displayFolder: string | undefined;
    readonly measureGroup: string | undefined;
    readonly parent: string | undefined;
    readonly value: string;
    readonly goal: string | undefined;
    readonly status: string | undefined;
    readonly trend: string | undefined;
    readonly weight: string | undefined;
    readonly time: string | undefined;
}

/** OLAP 维度（§18.10.1.24）。
 * @public
 */
export interface PivotDimension {
    readonly measure: boolean | undefined;
    readonly name: string;
    readonly uniqueName: string;
    readonly caption: string;
}

/** OLAP 度量组（§18.10.1.53）。
 * @public
 */
export interface PivotMeasureGroup {
    readonly name: string;
    readonly caption: string;
}

/** 度量组和维度的零基索引（§18.10.1.51）。
 * @public
 */
export interface PivotMeasureDimensionMap {
    readonly measureGroup: number | undefined;
    readonly dimension: number | undefined;
}

function xmlToken<T>(parse: (value: string) => T | undefined) {
    return (raw: string) => {
        const value = trimXmlWs(raw);
        return value === value.trim() ? parse(value) : undefined;
    };
}
const uint = xmlToken(parseUnsignedInt);
const int = xmlToken(parseSignedInt);
const booleanValue = xmlToken(parseXmlBoolean);

function readCacheList<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    name: string,
    read: (item: XmlStartTag) => T,
    min: 0 | 1,
) {
    // 共用列表读取器校验无符号整数，此处先排除非 XML 空白。
    const count = tag.attr('count');
    if (count !== undefined && count.trim() !== trimXmlWs(count))
        throw invalid(path, `Invalid count on <${tag.name}>`);
    return readList(r, tag, path, name, read, min, code);
}

function readExtensionLeaf(r: XmlReader, tag: XmlStartTag, path: string) {
    r.readChildren((child) => {
        if (child.namespace === tag.namespace || isSpreadsheetNs(child.namespace))
            throw invalid(path, `Unexpected <${child.name}> in <${tag.name}>`);
    });
}

export function readCacheFieldExtensions(r: XmlReader, path: string) {
    return readExtLst<X15CachedUniqueNamesExtension>(
        r,
        isSpreadsheetNs,
        code,
        path,
        (reader, _tag, uri) => {
            if (uri?.toUpperCase() !== '{4F2E5C28-24EA-4EB8-9CBF-B6C8F9C3D259}') return undefined;
            return readExtensionChild<X15CachedUniqueNamesExtension>(
                reader,
                X15,
                'cachedUniqueNames',
                path,
                () => {
                    const seen = new Set<number>();
                    const cachedUniqueName: { index: number; name: string }[] = [];
                    reader.readChildren((child) => {
                        if (child.namespace !== X15 && !isSpreadsheetNs(child.namespace)) return;
                        if (child.namespace !== X15 || child.name !== 'cachedUniqueName')
                            throw invalid(path, 'Expected <x15:cachedUniqueName>');
                        const index = required(child, path, 'index', uint, code);
                        if (seen.has(index))
                            throw invalid(path, `Duplicate cachedUniqueName index ${index}`);
                        seen.add(index);
                        cachedUniqueName.push({ index, name: requiredText(child, 'name', path) });
                        readExtensionLeaf(reader, child, path);
                    });
                    if (!cachedUniqueName.length)
                        throw invalid(path, 'Missing <x15:cachedUniqueName>');
                    return { type: 'cachedUniqueNames', uri, cachedUniqueName };
                },
                code,
            );
        },
    );
}

function readSetLevels(r: XmlReader, tag: XmlStartTag, path: string) {
    const count = optionalAttr(tag, path)('count', uint);
    const items: { hierarchy: number }[] = [];
    r.readChildren((child) => {
        if (child.namespace !== X14 && !isSpreadsheetNs(child.namespace)) return;
        if (child.namespace !== X14 || child.name !== 'setLevel')
            throw invalid(path, 'Expected <x14:setLevel>');
        items.push({ hierarchy: required(child, path, 'hierarchy', int, code) });
        readExtensionLeaf(r, child, path);
    });
    if (!items.length) throw invalid(path, 'Missing <x14:setLevel>');
    return { count, items };
}

function readNamedSet(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
): X14CacheHierarchyExtension {
    const attr = optionalAttr(tag, path);
    const flattenHierarchies = attr('flattenHierarchies', booleanValue);
    const measuresSet = attr('measuresSet', booleanValue);
    const hierarchizeDistinct = attr('hierarchizeDistinct', booleanValue);
    const ignore = attr('ignore', booleanValue);
    if (ignore && (flattenHierarchies || measuresSet || hierarchizeDistinct))
        throw invalid(path, 'Conflicting flags on <x14:cacheHierarchy> with ignore enabled');
    let setLevels: X14CacheHierarchyExtension['setLevels'];
    r.readChildren((child) => {
        if (child.namespace !== X14 && !isSpreadsheetNs(child.namespace)) return;
        if (child.namespace !== X14 || child.name !== 'setLevels' || setLevels)
            throw invalid(path, `Unexpected <${child.name}> in <x14:cacheHierarchy>`);
        setLevels = readSetLevels(r, child, path);
    });
    return {
        type: 'x14CacheHierarchy',
        uri,
        flattenHierarchies,
        measuresSet,
        hierarchizeDistinct,
        ignore,
        setLevels,
    };
}

function readHierarchyExtensions(r: XmlReader, path: string, measure: boolean | undefined) {
    return readExtLst<X14CacheHierarchyExtension | X15CacheHierarchyExtension>(
        r,
        isSpreadsheetNs,
        code,
        path,
        (reader, _tag, uri) => {
            if (uri?.toUpperCase() === '{8CF416AD-EC4C-4ABA-99F5-12A058AE0983}') {
                return readExtensionChild(
                    reader,
                    X14,
                    'cacheHierarchy',
                    path,
                    (tag) => readNamedSet(reader, tag, path, uri),
                    code,
                );
            }
            if (uri?.toUpperCase() !== '{B97F6D7D-B522-45F9-BDA1-12C45D357490}') return undefined;
            if (!measure) throw invalid(path, 'Expected measure for <x15:cacheHierarchy>');
            return readExtensionChild<X15CacheHierarchyExtension>(
                reader,
                X15,
                'cacheHierarchy',
                path,
                (child) => {
                    const aggregatedColumn = required(child, path, 'aggregatedColumn', int, code);
                    readExtensionLeaf(reader, child, path);
                    return { type: 'x15CacheHierarchy', uri, aggregatedColumn };
                },
                code,
            );
        },
    );
}

function readGroup(r: XmlReader, tag: XmlStartTag, path: string): PivotLevelGroup {
    const attr = optionalAttr(tag, path);
    let groupMembers: PivotLevelGroup['groupMembers'] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'groupMembers' || groupMembers)
            throw invalid(path, 'Expected one <groupMembers> in <group>');
        groupMembers = readCacheList(
            r,
            child,
            path,
            'groupMember',
            (member) => {
                const item = {
                    uniqueName: requiredText(member, 'uniqueName', path),
                    group: optionalAttr(member, path)('group', booleanValue),
                };
                readLeaf(r, member, path);
                return item;
            },
            1,
        );
    });
    if (!groupMembers) throw invalid(path, 'Missing <groupMembers> in <group>');
    return {
        name: requiredText(tag, 'name', path),
        uniqueName: requiredText(tag, 'uniqueName', path),
        caption: requiredText(tag, 'caption', path),
        uniqueParent: attr('uniqueParent', decodeXstring),
        id: attr('id', int),
        groupMembers,
    };
}

function readGroupLevel(r: XmlReader, tag: XmlStartTag, path: string): PivotGroupLevel {
    const attr = optionalAttr(tag, path);
    let groups: PivotGroupLevel['groups'];
    let extLst: PivotGroupLevel['extLst'] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name === 'groups' && !groups && !extLst) {
            groups = readCacheList(r, child, path, 'group', (item) => readGroup(r, item, path), 1);
        } else if (child.name === 'extLst' && !extLst) {
            extLst = readExtLst(r, isSpreadsheetNs, code, path);
        } else throw invalid(path, `Unexpected <${child.name}> in <groupLevel>`);
    });
    return {
        uniqueName: requiredText(tag, 'uniqueName', path),
        caption: requiredText(tag, 'caption', path),
        user: attr('user', booleanValue),
        customRollUp: attr('customRollUp', booleanValue),
        groups,
        extLst: extLst ?? [],
    };
}

function unsignedShort(raw: string) {
    const value = uint(raw);
    return value !== undefined && value <= 65535 ? value : undefined;
}

function readHierarchy(r: XmlReader, tag: XmlStartTag, path: string): PivotCacheHierarchy {
    const attr = optionalAttr(tag, path);
    const measure = attr('measure', booleanValue);
    const set = attr('set', booleanValue);
    if (measure && set) throw invalid(path, 'Conflicting measure and set in <cacheHierarchy>');
    let fieldsUsage: PivotCacheHierarchy['fieldsUsage'];
    let groupLevels: PivotCacheHierarchy['groupLevels'];
    let extLst: PivotCacheHierarchy['extLst'] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name === 'fieldsUsage' && !fieldsUsage && !groupLevels && !extLst) {
            fieldsUsage = readCacheList(
                r,
                child,
                path,
                'fieldUsage',
                (field) => {
                    const x = required(field, path, 'x', int, code);
                    readLeaf(r, field, path);
                    return { x };
                },
                0,
            );
            if (measure && fieldsUsage.items.length !== 1)
                throw invalid(path, 'Expected one <fieldUsage> for a measure');
        } else if (child.name === 'groupLevels' && !groupLevels && !extLst) {
            groupLevels = readCacheList(
                r,
                child,
                path,
                'groupLevel',
                (item) => readGroupLevel(r, item, path),
                1,
            );
        } else if (child.name === 'extLst' && !extLst) {
            extLst = readHierarchyExtensions(r, path, measure);
        } else throw invalid(path, `Unexpected <${child.name}> in <cacheHierarchy>`);
    });
    return {
        uniqueName: requiredText(tag, 'uniqueName', path),
        caption: attr('caption', decodeXstring),
        count: required(tag, path, 'count', uint, code),
        measure,
        set,
        parentSet: attr('parentSet', uint),
        iconSet: attr('iconSet', int),
        attribute: attr('attribute', booleanValue),
        time: attr('time', booleanValue),
        keyAttribute: attr('keyAttribute', booleanValue),
        defaultMemberUniqueName: attr('defaultMemberUniqueName', decodeXstring),
        allUniqueName: attr('allUniqueName', decodeXstring),
        allCaption: attr('allCaption', decodeXstring),
        dimensionUniqueName: attr('dimensionUniqueName', decodeXstring),
        displayFolder: attr('displayFolder', decodeXstring),
        measureGroup: attr('measureGroup', decodeXstring),
        measures: attr('measures', booleanValue),
        oneField: attr('oneField', booleanValue),
        memberValueDatatype: attr('memberValueDatatype', unsignedShort),
        unbalanced: attr('unbalanced', booleanValue),
        unbalancedGroup: attr('unbalancedGroup', booleanValue),
        hidden: attr('hidden', booleanValue),
        fieldsUsage,
        groupLevels,
        extLst: extLst ?? [],
    };
}

export function readCacheHierarchies(r: XmlReader, tag: XmlStartTag, path: string) {
    return readCacheList(r, tag, path, 'cacheHierarchy', (item) => readHierarchy(r, item, path), 0);
}

function readEntries<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    name: string,
    read: (item: XmlStartTag) => T,
) {
    return readCacheList(
        r,
        tag,
        path,
        name,
        (item) => {
            const value = read(item);
            readLeaf(r, item, path);
            return value;
        },
        0,
    );
}

export function readKpis(r: XmlReader, tag: XmlStartTag, path: string) {
    return readEntries(r, tag, path, 'kpi', (item): PivotCacheKpi => {
        const attr = optionalAttr(item, path);
        return {
            uniqueName: requiredText(item, 'uniqueName', path),
            caption: attr('caption', decodeXstring),
            displayFolder: attr('displayFolder', decodeXstring),
            measureGroup: attr('measureGroup', decodeXstring),
            parent: attr('parent', decodeXstring),
            value: requiredText(item, 'value', path),
            goal: attr('goal', decodeXstring),
            status: attr('status', decodeXstring),
            trend: attr('trend', decodeXstring),
            weight: attr('weight', decodeXstring),
            time: attr('time', decodeXstring),
        };
    });
}

export function readDimensions(r: XmlReader, tag: XmlStartTag, path: string) {
    return readEntries(
        r,
        tag,
        path,
        'dimension',
        (item): PivotDimension => ({
            measure: optionalAttr(item, path)('measure', booleanValue),
            name: requiredText(item, 'name', path),
            uniqueName: requiredText(item, 'uniqueName', path),
            caption: requiredText(item, 'caption', path),
        }),
    );
}

export function readMeasureGroups(r: XmlReader, tag: XmlStartTag, path: string) {
    return readEntries(
        r,
        tag,
        path,
        'measureGroup',
        (item): PivotMeasureGroup => ({
            name: requiredText(item, 'name', path),
            caption: requiredText(item, 'caption', path),
        }),
    );
}

export function readMaps(r: XmlReader, tag: XmlStartTag, path: string) {
    return readEntries(r, tag, path, 'map', (item): PivotMeasureDimensionMap => {
        const attr = optionalAttr(item, path);
        return {
            measureGroup: attr('measureGroup', uint),
            dimension: attr('dimension', uint),
        };
    });
}
