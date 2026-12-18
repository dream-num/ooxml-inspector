import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { validSourceRef } from '../../common/cell-ref.js';
import {
    SPREADSHEET_STRICT_NS,
    X14,
    isSpreadsheetNs,
    isSpreadsheetTag,
} from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnsignedByte,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
    trimXmlWs,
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
import { readSharedItems } from './shared-items.js';
import type { PivotSharedItems } from './shared-items.js';

export type { PivotSharedItem, PivotSharedItemFormatting } from '../shared/pivot-item.js';
export type { PivotSharedItems } from './shared-items.js';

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
    readonly tupleCache: boolean | undefined;
    readonly supportSubquery: boolean | undefined;
    readonly supportAdvancedDrill: boolean | undefined;
    readonly cacheSource: PivotCacheSource;
    readonly cacheFields: {
        readonly count: number | undefined;
        readonly fields: readonly PivotCacheField[];
    };
    readonly extLst: readonly (
        | UnknownExtension
        | X14PivotCacheDefinitionExtension
        | DataSourceCleanExtension
    )[];
}

/**
 * 保存时的透视缓存同步声明。源数据与缓存记录仍可能不同。
 * @public
 */
export interface DataSourceCleanExtension {
    readonly type: 'dataSourceClean';
    readonly uri: string;
    readonly value: true;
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
    readonly extLst: readonly UnknownExtension[];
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
    readonly mpMap: readonly { readonly v: number | undefined }[];
    readonly extLst: readonly UnknownExtension[];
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

function readDefinitionExtensions(r: XmlReader, path: string): PivotCacheDefinitionPart['extLst'] {
    const code = 'INVALID_PIVOT_CACHE_DEFINITION';
    return readExtLst<X14PivotCacheDefinitionExtension | DataSourceCleanExtension>(
        r,
        isSpreadsheetNs,
        code,
        path,
        (reader, _tag, uri) => {
            if (uri?.toUpperCase() === '{F4336242-56EE-4DD3-A5F7-E900642BF6E9}') {
                return readExtensionChild<DataSourceCleanExtension>(
                    reader,
                    'http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean',
                    'dataSourceClean',
                    path,
                    () => {
                        const raw = reader.readSimpleText();
                        const value = raw === undefined ? undefined : trimXmlWs(raw);
                        if (value !== '1' && value !== 'true') {
                            throw invalid(path, 'Expected true or 1 in <dataSourceClean>');
                        }
                        return { type: 'dataSourceClean', uri, value: true };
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
                if (child.name === 'extLst') extLst = readDefinitionExtensions(r, path);
            }
        });
        if (!cacheSource || !cacheFields)
            throw invalid(path, 'Missing <cacheSource> or <cacheFields>');
        return {
            path,
            rawPart: part,
            xmlDocument: createLazyXmlDocument(bytes),
            ...attrs,
            cacheSource,
            cacheFields,
            extLst,
        };
    });
}

function readSource(r: XmlReader, tag: XmlStartTag, path: string): PivotCacheSource {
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
    let extLst: readonly UnknownExtension[] = [];
    let seen = false;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (seen) throw invalid(path, 'Multiple children in <cacheSource>');
        seen = true;
        if (child.name === 'worksheetSource') {
            const attr = optionalAttr(child, path);
            const ref = child.attr('ref');
            if (ref !== undefined && !validSourceRef(ref))
                throw invalid(path, 'Invalid ref on <worksheetSource>');
            worksheetSource = {
                ref,
                name: attr('name', decodeXstring),
                sheet: attr('sheet', decodeXstring),
                rId: relationshipId(child, path),
            };
            readLeaf(r, child, path);
        } else if (child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PIVOT_CACHE_DEFINITION', path);
        } else if (child.name !== 'consolidation') {
            throw invalid(path, `Unexpected <${child.name}> in <cacheSource>`);
        }
    });
    return { type, connectionId, worksheetSource, extLst };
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
    let extLst: readonly UnknownExtension[] | undefined;
    let seenGroup = false;
    const mpMap: { v: number | undefined }[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (extLst) throw invalid(path, 'Unexpected element after <extLst> in <cacheField>');
        if (child.name === 'sharedItems' && !sharedItems && !seenGroup && !mpMap.length) {
            sharedItems = readSharedItems(r, child, path);
        } else if (child.name === 'fieldGroup' && !seenGroup && !mpMap.length) {
            seenGroup = true;
        } else if (child.name === 'mpMap') {
            mpMap.push({ v: optionalAttr(child, path)('v', parseSignedInt) });
            readLeaf(r, child, path);
        } else if (child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PIVOT_CACHE_DEFINITION', path);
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
        mpMap,
        extLst: extLst ?? [],
    };
}
