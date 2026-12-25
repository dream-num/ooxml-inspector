import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { SPREADSHEET_NS, X14, X15, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { invalid, optional, xmlToken } from '../shared/pivot-attributes.js';

const LAYOUT_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout';
const METHODS = [
    'equalAllocation',
    'equalIncrement',
    'weightedAllocation',
    'weightedIncrement',
] as const;
const CHILDREN = ['pivotEdits', 'pivotChanges', 'conditionalFormats'];

/** 透视表模拟分析的分配方法（[MS-XLSX] §2.7.12）。
 * @public
 */
export type PivotAllocationMethod = (typeof METHODS)[number];

/** x14 透视表定义的属性（[MS-XLSX] §2.6.32）。子区块可从透视表的 XML Tree 查看。
 * @public
 */
export interface X14PivotTableDefinitionExtension {
    readonly type: 'pivotTableDefinition';
    readonly uri: string;
    readonly fillDownLabelsDefault: boolean | undefined;
    readonly visualTotalsForSets: boolean | undefined;
    readonly calculatedMembersInFilters: boolean | undefined;
    readonly altText: string | undefined;
    readonly altTextSummary: string | undefined;
    readonly enableEdit: boolean | undefined;
    readonly autoApply: boolean | undefined;
    readonly allocationMethod: PivotAllocationMethod | undefined;
    readonly weightExpression: string | undefined;
    readonly hideValuesRow: boolean | undefined;
}

/** 透视表布局默认值（[MS-XLSX] §2.6.156）。属性名沿用文件中的首字母大写。
 * @public
 */
export interface PivotTableDefinition16Extension {
    readonly type: 'pivotTableDefinition16';
    readonly uri: string;
    readonly EnabledSubtotalsDefault: boolean | undefined;
    readonly SubtotalsOnTopDefault: boolean | undefined;
    readonly InsertBlankRowDefault: boolean | undefined;
}

/** 透视表字段列表活动选项卡中的顶层对象（[MS-XLSX] §2.6.94）。 @public */
export interface PivotFieldListActiveTabTopLevelEntity {
    readonly name: string;
    /** 0 表示 OLAP 维度，1 表示工作簿表。省略不补零。 */
    readonly type: number | undefined;
}

/** 透视表的字段列表设置（[MS-XLSX] §2.6.96）。 @public */
export interface X15PivotTableUISettingsExtension {
    readonly type: 'pivotTableUISettings';
    readonly uri: string;
    readonly sourceDataName: string | undefined;
    readonly relNeededHidden: boolean | undefined;
    readonly activeTabTopLevelEntities: readonly PivotFieldListActiveTabTopLevelEntity[];
    readonly extLst: readonly UnknownExtension[];
}

/** 透视表定义的根级扩展。
 * @public
 */
export type PivotTableExtension =
    | X14PivotTableDefinitionExtension
    | X15PivotTableUISettingsExtension
    | PivotTableDefinition16Extension
    | UnknownExtension;

function flag(tag: XmlStartTag, path: string, name: string) {
    return optional(tag, path, name, parseXmlBoolean);
}

function readDefinition(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
): X14PivotTableDefinitionExtension {
    function text(name: string, limit: number) {
        const raw = tag.attr(name);
        if (raw === undefined) return;
        const value = decodeXstring(raw);
        if (value.length > limit && Array.from(value).length > limit)
            throw invalid(path, `Too long ${name} on x14:pivotTableDefinition`);
        return value;
    }
    const method = tag.attr('allocationMethod');
    const allocationMethod = METHODS.find((value) => value === method);
    if (method !== undefined && allocationMethod === undefined)
        throw invalid(path, 'Invalid allocationMethod on x14:pivotTableDefinition');
    const attrs = {
        fillDownLabelsDefault: flag(tag, path, 'fillDownLabelsDefault'),
        visualTotalsForSets: flag(tag, path, 'visualTotalsForSets'),
        calculatedMembersInFilters: flag(tag, path, 'calculatedMembersInFilters'),
        altText: text('altText', 2000),
        altTextSummary: text('altTextSummary', 2000),
        enableEdit: flag(tag, path, 'enableEdit'),
        autoApply: flag(tag, path, 'autoApply'),
        allocationMethod,
        weightExpression: text('weightExpression', 65535),
        hideValuesRow: flag(tag, path, 'hideValuesRow'),
    };
    let last = -1;
    r.readChildren((child) => {
        const index = CHILDREN.indexOf(child.name);
        if (child.namespace !== X14 || index <= last)
            throw invalid(path, `Unexpected <${child.name}> in x14:pivotTableDefinition`);
        last = index;
    });
    return { type: 'pivotTableDefinition', uri, ...attrs };
}

function readLayout(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
): PivotTableDefinition16Extension {
    const attrs = {
        EnabledSubtotalsDefault: flag(tag, path, 'EnabledSubtotalsDefault'),
        SubtotalsOnTopDefault: flag(tag, path, 'SubtotalsOnTopDefault'),
        InsertBlankRowDefault: flag(tag, path, 'InsertBlankRowDefault'),
    };
    r.readChildren((child) => {
        throw invalid(path, `Unexpected <${child.name}> in pivotTableDefinition16`);
    });
    return { type: 'pivotTableDefinition16', uri, ...attrs };
}

function readUISettings(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
    hostNs: string | undefined,
): X15PivotTableUISettingsExtension {
    const sourceDataName = optional(tag, path, 'sourceDataName', decodeXstring);
    const relNeededHidden = optional(tag, path, 'relNeededHidden', xmlToken(parseXmlBoolean));
    const activeTabTopLevelEntities: PivotFieldListActiveTabTopLevelEntity[] = [];
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace))
            throw invalid(path, `Unexpected <${child.name}> in pivotTableUISettings`);
        if (child.namespace !== X15) return;
        if (extLst) throw invalid(path, 'Unexpected child after extLst in pivotTableUISettings');
        if (child.name === 'extLst') {
            // §5.3 引入 Transitional 的 CT_ExtensionList，也支持宿主版本。单个列表只取一版。
            let entryNs: string | undefined;
            extLst = readExtLst(
                r,
                (ns) => {
                    if (ns === X15)
                        throw invalid(path, 'Unexpected x15 child in pivotTableUISettings extLst');
                    if (!isSpreadsheetNs(ns)) return false;
                    entryNs ??= ns;
                    if (ns !== entryNs || (ns !== hostNs && ns !== SPREADSHEET_NS))
                        throw invalid(
                            path,
                            'Mixed SpreadsheetML namespaces in pivotTableUISettings',
                        );
                    return true;
                },
                'INVALID_PIVOT_TABLE',
                path,
            );
            return;
        }
        if (child.name !== 'activeTabTopLevelEntity')
            throw invalid(path, `Unexpected <${child.name}> in pivotTableUISettings`);
        const name = child.attr('name');
        if (name === undefined) throw invalid(path, 'Missing name on activeTabTopLevelEntity');
        const type = optional(child, path, 'type', xmlToken(parseUnsignedInt));
        r.readChildren((nested) => {
            if (nested.namespace === X15 || isSpreadsheetNs(nested.namespace))
                throw invalid(path, `Unexpected <${nested.name}> in activeTabTopLevelEntity`);
        });
        activeTabTopLevelEntities.push({ name, type });
    });
    return {
        type: 'pivotTableUISettings',
        uri,
        sourceDataName,
        relNeededHidden,
        activeTabTopLevelEntities,
        extLst: extLst ?? [],
    };
}

export function readPivotTableExtensions(
    r: XmlReader,
    path: string,
    hostNs: string | undefined,
    listNs: string | undefined,
): readonly PivotTableExtension[] {
    const code = 'INVALID_PIVOT_TABLE';
    return readExtLst<PivotTableExtension>(r, isSpreadsheetNs, code, path, (reader, entry, uri) => {
        if (!uri) return;
        switch (uri.toUpperCase()) {
            case '{962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2}':
                return readExtensionChild(
                    reader,
                    X14,
                    'pivotTableDefinition',
                    path,
                    (tag) => readDefinition(reader, tag, path, uri),
                    code,
                );
            case '{E67621CE-5B39-4880-91FE-76760E9C1902}':
                if (listNs !== hostNs || entry.namespace !== hostNs)
                    throw invalid(path, 'Mixed SpreadsheetML namespaces in pivotTableUISettings');
                return readExtensionChild(
                    reader,
                    X15,
                    'pivotTableUISettings',
                    path,
                    (tag) => readUISettings(reader, tag, path, uri, hostNs),
                    code,
                );
            case '{747A6164-185A-40DC-8AA5-F01512510D54}':
                return readExtensionChild(
                    reader,
                    LAYOUT_NS,
                    'pivotTableDefinition16',
                    path,
                    (tag) => readLayout(reader, tag, path, uri),
                    code,
                );
        }
    });
}
