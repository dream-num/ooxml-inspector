import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import type { TimelinePivotCacheDefinitionExtension } from '../timelines/references.js';

import {
    SPREADSHEET_STRICT_NS,
    X14,
    X15,
    isSpreadsheetNs,
    isSpreadsheetTag,
} from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnsignedByte,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
} from '../../common/xml-attr.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import {
    dateTime,
    invalid,
    optionalAttr,
    readLeaf,
    relationshipId,
    requiredText,
} from '../shared/pivot-cache-attributes.js';
import { type PivotCalculatedItem, readCalculatedItems } from './calculated-items.js';
import { type PivotCalculatedMember, readCalculatedMembers } from './calculated-members.js';
import { readFieldGroup } from './field-group.js';
import type { PivotFieldGroup } from './field-group.js';
import {
    type PivotCacheHierarchy,
    type PivotCacheKpi,
    type PivotDimension,
    type PivotMeasureDimensionMap,
    type PivotMeasureGroup,
    type X15CachedUniqueNamesExtension,
    readCacheFieldExtensions,
    readCacheHierarchies,
    readDimensions,
    readKpis,
    readMaps,
    readMeasureGroups,
} from './olap.js';
import { readSharedItems } from './shared-items.js';
import type { PivotSharedItems } from './shared-items.js';
import { type PivotCacheSource, readSource } from './source.js';
import { type PivotTupleCache, readTupleCache } from './tuple-cache.js';

export type { PivotSharedItem, PivotSharedItemFormatting } from '../shared/pivot-item.js';
export type { PivotCalculatedItem } from './calculated-items.js';
export type { PivotFieldGroup, PivotRangePr } from './field-group.js';
export type { PivotSharedItems } from './shared-items.js';
export type {
    PivotCacheSource,
    PivotConsolidation,
    PivotConsolidationPage,
    PivotRangeSet,
} from './source.js';

/**
 * 透视缓存定义（ECMA-376 Part 1 §18.10.1.67）。记录 Part 单独存储。
 * @public
 */
export interface PivotCacheDefinitionPart extends XmlPartModel {
    /** 指向缓存记录的关系 ID。即便 recordCount 非零，该关系也可能缺失。 */
    readonly rId: string | undefined;
    readonly invalid: boolean | undefined;
    readonly saveData: boolean | undefined;
    readonly refreshOnLoad: boolean | undefined;
    readonly optimizeMemory: boolean | undefined;
    readonly enableRefresh: boolean | undefined;
    readonly refreshedBy: string | undefined;
    readonly refreshedDate: number | undefined;
    readonly refreshedDateIso: string | undefined;
    readonly backgroundQuery: boolean | undefined;
    readonly missingItemsLimit: number | undefined;
    readonly createdVersion: number | undefined;
    readonly refreshedVersion: number | undefined;
    readonly minRefreshableVersion: number | undefined;
    readonly recordCount: number | undefined;
    readonly upgradeOnRefresh: boolean | undefined;
    /** 根元素的 tupleCache 属性，独立于同名子元素。 */
    readonly tupleCache: boolean | undefined;
    readonly supportSubquery: boolean | undefined;
    readonly supportAdvancedDrill: boolean | undefined;
    readonly cacheSource: PivotCacheSource;
    readonly cacheFields: {
        readonly count: number | undefined;
        readonly fields: readonly PivotCacheField[];
    };
    readonly cacheHierarchies:
        | { readonly count: number | undefined; readonly items: readonly PivotCacheHierarchy[] }
        | undefined;
    readonly kpis:
        | { readonly count: number | undefined; readonly items: readonly PivotCacheKpi[] }
        | undefined;
    /** tupleCache 子元素（§18.10.1.94）。不根据同名属性补全或过滤。 */
    readonly tupleCacheData: PivotTupleCache | undefined;
    readonly calculatedMembers:
        | { readonly count: number | undefined; readonly items: readonly PivotCalculatedMember[] }
        | undefined;
    readonly dimensions:
        | { readonly count: number | undefined; readonly items: readonly PivotDimension[] }
        | undefined;
    readonly measureGroups:
        | { readonly count: number | undefined; readonly items: readonly PivotMeasureGroup[] }
        | undefined;
    readonly maps:
        | {
              readonly count: number | undefined;
              readonly items: readonly PivotMeasureDimensionMap[];
          }
        | undefined;
    readonly calculatedItems:
        | { readonly count: number | undefined; readonly items: readonly PivotCalculatedItem[] }
        | undefined;
    readonly extLst: readonly (
        | UnknownExtension
        | TimelinePivotCacheDefinitionExtension
        | X14PivotCacheDefinitionExtension
        | CacheVersionInfoExtension
        | DataSourceCleanExtension
    )[];
}

/**
 * 透视缓存刷新特性（[MS-XLSX] §2.6.225）。名称按原顺序保留，允许重复和空字符串。
 * @public
 */
export interface CacheVersionInfoExtension {
    readonly type: 'cacheVersionInfo';
    readonly uri: string;
    /** 刷新此缓存所需的特性。 */
    readonly requiredFeature: readonly string[];
    /** 上次刷新使用的特性，不代表当前刷新设置。 */
    readonly lastRefreshFeature: readonly string[];
}

/**
 * 保存时的透视缓存同步声明。源数据与缓存记录仍可能不同。
 * @public
 */
export interface DataSourceCleanExtension {
    readonly type: 'dataSourceClean';
    readonly uri: string;
    /** 空元素保留为 undefined。 */
    readonly value: boolean | undefined;
}

/** 透视缓存扩展。pivotCacheId 供切片器引用。
 * @public
 */
export interface X14PivotCacheDefinitionExtension {
    readonly type: 'pivotCacheDefinition';
    readonly uri: string;
    readonly pivotCacheId: number | undefined;
    readonly slicerData: boolean | undefined;
    readonly supportSubqueryNonVisual: boolean | undefined;
    readonly supportSubqueryCalcMem: boolean | undefined;
    readonly supportAddCalcMems: boolean | undefined;
}

/**
 * 透视缓存字段（ECMA-376 Part 1 §18.10.1.3）。
 * @public
 */
export interface PivotCacheField {
    readonly name: string;
    readonly caption: string | undefined;
    readonly propertyName: string | undefined;
    readonly serverField: boolean | undefined;
    readonly uniqueList: boolean | undefined;
    readonly numFmtId: number | undefined;
    readonly formula: string | undefined;
    readonly sqlType: number | undefined;
    readonly hierarchy: number | undefined;
    readonly level: number | undefined;
    readonly databaseField: boolean | undefined;
    readonly mappingCount: number | undefined;
    readonly memberPropertyField: boolean | undefined;
    readonly sharedItems: PivotSharedItems | undefined;
    readonly fieldGroup: PivotFieldGroup | undefined;
    readonly mpMap: readonly { readonly v: number | undefined }[];
    readonly extLst: readonly (UnknownExtension | X15CachedUniqueNamesExtension)[];
}

function readAttributes(tag: XmlStartTag, path: string) {
    const attr = optionalAttr(tag, path);
    if (tag.namespace === SPREADSHEET_STRICT_NS && tag.attr('refreshedDate') !== undefined) {
        throw invalid(path, 'Unexpected refreshedDate in Strict pivotCacheDefinition');
    }
    return {
        rId: relationshipId(tag, path),
        invalid: attr('invalid', parseXmlBoolean),
        saveData: attr('saveData', parseXmlBoolean),
        refreshOnLoad: attr('refreshOnLoad', parseXmlBoolean),
        optimizeMemory: attr('optimizeMemory', parseXmlBoolean),
        enableRefresh: attr('enableRefresh', parseXmlBoolean),
        refreshedBy: attr('refreshedBy', decodeXstring),
        refreshedDate: attr('refreshedDate', parseXmlDouble),
        refreshedDateIso: attr('refreshedDateIso', dateTime),
        backgroundQuery: attr('backgroundQuery', parseXmlBoolean),
        missingItemsLimit: attr('missingItemsLimit', parseUnsignedInt),
        createdVersion: attr('createdVersion', parseUnsignedByte),
        refreshedVersion: attr('refreshedVersion', parseUnsignedByte),
        minRefreshableVersion: attr('minRefreshableVersion', parseUnsignedByte),
        recordCount: attr('recordCount', parseUnsignedInt),
        upgradeOnRefresh: attr('upgradeOnRefresh', parseXmlBoolean),
        tupleCache: attr('tupleCache', parseXmlBoolean),
        supportSubquery: attr('supportSubquery', parseXmlBoolean),
        supportAdvancedDrill: attr('supportAdvancedDrill', parseXmlBoolean),
    };
}

// cacheFields 之后的可选区块各至多出现一次。未建模的内容可从 XML Tree 读取。
const optionalSections = [
    'cacheHierarchies',
    'kpis',
    'tupleCache',
    'calculatedItems',
    'calculatedMembers',
    'dimensions',
    'measureGroups',
    'maps',
    'extLst',
];

const versionNs = 'http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo';

function readCacheVersionInfo(r: XmlReader, path: string, uri: string): CacheVersionInfoExtension {
    const requiredFeature: string[] = [];
    const lastRefreshFeature: string[] = [];
    r.readChildren((child) => {
        if (child.namespace !== versionNs) return;
        const text = r.readSimpleText();
        if (text === undefined) throw invalid(path, `Expected text in <${child.name}>`);
        if (child.name === 'requiredFeature' && !lastRefreshFeature.length)
            requiredFeature.push(text);
        else if (child.name === 'lastRefreshFeature') lastRefreshFeature.push(text);
        else throw invalid(path, `Unexpected <${child.name}> in <cacheVersionInfo>`);
    });
    return { type: 'cacheVersionInfo', uri, requiredFeature, lastRefreshFeature };
}

type DefinitionExtension = Exclude<PivotCacheDefinitionPart['extLst'][number], UnknownExtension>;

function readDefinitionExtensions(r: XmlReader, path: string): PivotCacheDefinitionPart['extLst'] {
    const code = 'INVALID_PIVOT_CACHE_DEFINITION';
    return readExtLst<DefinitionExtension>(
        r,
        isSpreadsheetNs,
        code,
        path,
        (reader, _tag, uri): DefinitionExtension | undefined => {
            if (uri?.toUpperCase() === '{5DA0FC9A-693D-419C-AD59-312A39285967}') {
                return readExtensionChild<TimelinePivotCacheDefinitionExtension>(
                    reader,
                    X15,
                    'timelinePivotCacheDefinition',
                    path,
                    (tag) => {
                        const timelineData = optionalAttr(tag, path)('timelineData', (raw) =>
                            /^[ \t\r\n]*(?:1|true|0|false)[ \t\r\n]*$/.test(raw)
                                ? parseXmlBoolean(raw)
                                : undefined,
                        );
                        reader.readChildren((child) => {
                            if (
                                child.namespace === X15 ||
                                child.namespace === X14 ||
                                isSpreadsheetNs(child.namespace)
                            )
                                throw invalid(
                                    path,
                                    'Unexpected child of timelinePivotCacheDefinition',
                                );
                        });
                        return { type: 'timelinePivotCacheDefinition', uri, timelineData };
                    },
                    code,
                );
            }
            if (uri?.toUpperCase() === '{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}') {
                return readExtensionChild(
                    reader,
                    versionNs,
                    'cacheVersionInfo',
                    path,
                    () => readCacheVersionInfo(reader, path, uri),
                    code,
                );
            }
            if (uri?.toUpperCase() === '{F4336242-56EE-4DD3-A5F7-E900642BF6E9}') {
                return readExtensionChild<DataSourceCleanExtension>(
                    reader,
                    'http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean',
                    'dataSourceClean',
                    path,
                    () => {
                        const raw = reader.readSimpleText();
                        if (raw === '') return { type: 'dataSourceClean', uri, value: undefined };
                        // 只接受 XML 空白。空元素与显式假值分别保留。
                        const token = raw?.match(/^[ \t\r\n]*(1|true|0|false)[ \t\r\n]*$/)?.[1];
                        if (!token) throw invalid(path, 'Expected a boolean in <dataSourceClean>');
                        return {
                            type: 'dataSourceClean',
                            uri,
                            value: token === '1' || token === 'true',
                        };
                    },
                    code,
                );
            }
            if (uri?.toUpperCase() !== '{725AE2AE-9491-48BE-B2B4-4EB974FC3084}') return;
            return readExtensionChild(
                reader,
                X14,
                'pivotCacheDefinition',
                path,
                (tag) => {
                    const attr = optionalAttr(tag, path);
                    reader.readChildren((child) => {
                        throw invalid(
                            path,
                            `Unexpected <${child.name}> in <x14:pivotCacheDefinition>`,
                        );
                    });
                    return {
                        type: 'pivotCacheDefinition' as const,
                        uri,
                        pivotCacheId: attr('pivotCacheId', parseUnsignedInt),
                        slicerData: attr('slicerData', parseXmlBoolean),
                        supportSubqueryNonVisual: attr('supportSubqueryNonVisual', parseXmlBoolean),
                        supportSubqueryCalcMem: attr('supportSubqueryCalcMem', parseXmlBoolean),
                        supportAddCalcMems: attr('supportAddCalcMems', parseXmlBoolean),
                    };
                },
                code,
            );
        },
    );
}

export function parsePivotCacheDefinitionPart(part: Part): PivotCacheDefinitionPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'pivotCacheDefinition'))
            throw invalid(path, 'Expected <pivotCacheDefinition>');
        const attrs = readAttributes(root, path);
        let cacheSource: PivotCacheSource | undefined;
        let cacheFields: PivotCacheDefinitionPart['cacheFields'] | undefined;
        let cacheHierarchies: PivotCacheDefinitionPart['cacheHierarchies'];
        let kpis: PivotCacheDefinitionPart['kpis'];
        let tupleCacheData: PivotTupleCache | undefined;
        let calculatedMembers: PivotCacheDefinitionPart['calculatedMembers'];
        let dimensions: PivotCacheDefinitionPart['dimensions'];
        let measureGroups: PivotCacheDefinitionPart['measureGroups'];
        let maps: PivotCacheDefinitionPart['maps'];
        let calculatedItems: PivotCacheDefinitionPart['calculatedItems'];
        let extLst: PivotCacheDefinitionPart['extLst'] = [];
        let lastSection = -1;
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) return;
            if (child.name === 'cacheSource' && !cacheSource) {
                cacheSource = readSource(r, child, path);
            } else if (child.name === 'cacheFields' && cacheSource && !cacheFields) {
                cacheFields = readFields(r, child, path);
            } else {
                const section = optionalSections.indexOf(child.name);
                if (!cacheFields || section <= lastSection)
                    throw invalid(path, `Unexpected <${child.name}> in <pivotCacheDefinition>`);
                lastSection = section;
                if (child.name === 'tupleCache' || child.name === 'calculatedMembers') {
                    if (child.namespace !== root.namespace)
                        throw invalid(path, `Unexpected namespace on <${child.name}>`);
                    if (child.name === 'tupleCache')
                        tupleCacheData = readTupleCache(r, child, path);
                    else calculatedMembers = readCalculatedMembers(r, child, path);
                }
                if (child.name === 'cacheHierarchies')
                    cacheHierarchies = readCacheHierarchies(r, child, path);
                if (child.name === 'kpis') kpis = readKpis(r, child, path);
                if (child.name === 'dimensions') dimensions = readDimensions(r, child, path);
                if (child.name === 'measureGroups')
                    measureGroups = readMeasureGroups(r, child, path);
                if (child.name === 'maps') maps = readMaps(r, child, path);
                if (child.name === 'calculatedItems')
                    calculatedItems = readCalculatedItems(r, child, path);
                if (child.name === 'extLst') extLst = readDefinitionExtensions(r, path);
            }
        });
        if (!cacheSource || !cacheFields)
            throw invalid(path, 'Missing <cacheSource> or <cacheFields>');
        return {
            ...createXmlPartBase(part, bytes),
            ...attrs,
            cacheSource,
            cacheFields,
            cacheHierarchies,
            kpis,
            dimensions,
            measureGroups,
            maps,
            calculatedItems,
            tupleCacheData,
            calculatedMembers,
            extLst,
        };
    });
}

function readFields(r: XmlReader, tag: XmlStartTag, path: string) {
    const count = optionalAttr(tag, path)('count', parseUnsignedInt);
    const fields: PivotCacheField[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'cacheField') throw invalid(path, 'Expected <cacheField>');
        fields.push(readField(r, child, path));
    });
    return { count, fields };
}

function readField(r: XmlReader, tag: XmlStartTag, path: string): PivotCacheField {
    const attr = optionalAttr(tag, path);
    const name = requiredText(tag, 'name', path);
    let sharedItems: PivotSharedItems | undefined;
    let extLst: PivotCacheField['extLst'] | undefined;
    let fieldGroup: PivotFieldGroup | undefined;
    const mpMap: { v: number | undefined }[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (extLst) throw invalid(path, 'Unexpected element after <extLst> in <cacheField>');
        if (child.name === 'sharedItems' && !sharedItems && !fieldGroup && !mpMap.length) {
            sharedItems = readSharedItems(r, child, path);
        } else if (child.name === 'fieldGroup' && !fieldGroup && !mpMap.length) {
            fieldGroup = readFieldGroup(r, child, path);
        } else if (child.name === 'mpMap') {
            mpMap.push({ v: optionalAttr(child, path)('v', parseSignedInt) });
            readLeaf(r, child, path);
        } else if (child.name === 'extLst') {
            extLst = readCacheFieldExtensions(r, path);
        } else throw invalid(path, `Unexpected <${child.name}> in <cacheField>`);
    });
    return {
        name,
        caption: attr('caption', decodeXstring),
        propertyName: attr('propertyName', decodeXstring),
        serverField: attr('serverField', parseXmlBoolean),
        uniqueList: attr('uniqueList', parseXmlBoolean),
        numFmtId: attr('numFmtId', parseUnsignedInt),
        formula: attr('formula', decodeXstring),
        sqlType: attr('sqlType', parseSignedInt),
        hierarchy: attr('hierarchy', parseSignedInt),
        level: attr('level', parseUnsignedInt),
        databaseField: attr('databaseField', parseXmlBoolean),
        mappingCount: attr('mappingCount', parseUnsignedInt),
        memberPropertyField: attr('memberPropertyField', parseXmlBoolean),
        sharedItems,
        fieldGroup,
        mpMap,
        extLst: extLst ?? [],
    };
}
