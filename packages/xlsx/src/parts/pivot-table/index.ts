import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import type {
    PivotAxisItem,
    PivotDataField,
    PivotField,
    PivotFieldItem,
    PivotPageField,
    PivotTableStyleInfo,
} from './fields.js';
import {
    readAxisField,
    readAxisIndex,
    readAxisItemAttributes,
    readDataAttributes,
    readFieldAttributes,
    readFieldItem,
    readPageAttributes,
    readStyle,
    readTableAttributes,
} from './layout-attributes.js';

import { parseLenientCellRange } from '../../common/cell-ref.js';
import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { type PivotArea, readPivotArea } from '../shared/pivot-area.js';
import { invalid, optional, required } from '../shared/pivot-attributes.js';
import { readPivotTableExtensions } from './extensions.js';
import type { PivotTableExtension } from './extensions.js';
import { readPivotFilters } from './filters.js';
import type { PivotFilters } from './filters.js';
import { readChartFormats, readConditionalFormats, readFormats } from './formats.js';
import type { PivotChartFormat, PivotConditionalFormat, PivotFormat } from './formats.js';

import {
    type PivotHierarchiesUsage,
    type PivotHierarchy,
    readHierarchiesUsage,
    readPivotHierarchies,
} from './hierarchies.js';

export type {
    PivotAllocationMethod,
    PivotTableDefinition16Extension,
    PivotFieldListActiveTabTopLevelEntity,
    X15PivotTableUISettingsExtension,
    PivotTableExtension,
    X14PivotTableDefinitionExtension,
} from './extensions.js';

/**
 * 工作表关联的数据透视表定义（ECMA-376 Part 1 §18.10.1.73）。
 * @public
 */
export interface PivotTablePart extends XmlPartModel {
    readonly name: string;
    /** 工作簿内的缓存 ID，读取透视表时不解析缓存定义。 */
    readonly cacheId: number;
    readonly dataCaption: string;
    readonly grandTotalCaption: string | undefined;
    readonly errorCaption: string | undefined;
    readonly missingCaption: string | undefined;
    readonly pageStyle: string | undefined;
    readonly pivotTableStyle: string | undefined;
    readonly vacatedStyle: string | undefined;
    readonly tag: string | undefined;
    readonly rowHeaderCaption: string | undefined;
    readonly colHeaderCaption: string | undefined;
    readonly dataPosition: number | undefined;
    readonly autoFormatId: number | undefined;
    readonly pageWrap: number | undefined;
    readonly indent: number | undefined;
    readonly chartFormat: number | undefined;
    readonly updatedVersion: number | undefined;
    readonly minRefreshableVersion: number | undefined;
    readonly createdVersion: number | undefined;
    readonly dataOnRows: boolean | undefined;
    readonly applyNumberFormats: boolean | undefined;
    readonly applyBorderFormats: boolean | undefined;
    readonly applyFontFormats: boolean | undefined;
    readonly applyPatternFormats: boolean | undefined;
    readonly applyAlignmentFormats: boolean | undefined;
    readonly applyWidthHeightFormats: boolean | undefined;
    readonly showError: boolean | undefined;
    readonly showMissing: boolean | undefined;
    readonly asteriskTotals: boolean | undefined;
    readonly showItems: boolean | undefined;
    readonly editData: boolean | undefined;
    readonly disableFieldList: boolean | undefined;
    readonly showCalcMbrs: boolean | undefined;
    readonly visualTotals: boolean | undefined;
    readonly showMultipleLabel: boolean | undefined;
    readonly showDataDropDown: boolean | undefined;
    readonly showDrill: boolean | undefined;
    readonly printDrill: boolean | undefined;
    readonly showMemberPropertyTips: boolean | undefined;
    readonly showDataTips: boolean | undefined;
    readonly enableWizard: boolean | undefined;
    readonly enableDrill: boolean | undefined;
    readonly enableFieldProperties: boolean | undefined;
    readonly preserveFormatting: boolean | undefined;
    readonly useAutoFormatting: boolean | undefined;
    readonly pageOverThenDown: boolean | undefined;
    readonly subtotalHiddenItems: boolean | undefined;
    readonly rowGrandTotals: boolean | undefined;
    readonly colGrandTotals: boolean | undefined;
    readonly fieldPrintTitles: boolean | undefined;
    readonly itemPrintTitles: boolean | undefined;
    readonly mergeItem: boolean | undefined;
    readonly showDropZones: boolean | undefined;
    readonly showEmptyRow: boolean | undefined;
    readonly showEmptyCol: boolean | undefined;
    readonly showHeaders: boolean | undefined;
    readonly compact: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly outlineData: boolean | undefined;
    readonly compactData: boolean | undefined;
    readonly published: boolean | undefined;
    readonly gridDropZones: boolean | undefined;
    readonly immersive: boolean | undefined;
    readonly multipleFieldFilters: boolean | undefined;
    readonly fieldListSortAscending: boolean | undefined;
    readonly mdxSubqueries: boolean | undefined;
    readonly customListSort: boolean | undefined;
    readonly pivotFields:
        | { readonly count: number | undefined; readonly fields: readonly PivotField[] }
        | undefined;
    readonly rowFields:
        | { readonly count: number | undefined; readonly fields: readonly { readonly x: number }[] }
        | undefined;
    readonly rowItems:
        | { readonly count: number | undefined; readonly items: readonly PivotAxisItem[] }
        | undefined;
    readonly colFields:
        | { readonly count: number | undefined; readonly fields: readonly { readonly x: number }[] }
        | undefined;
    readonly colItems:
        | { readonly count: number | undefined; readonly items: readonly PivotAxisItem[] }
        | undefined;
    readonly pageFields:
        | { readonly count: number | undefined; readonly fields: readonly PivotPageField[] }
        | undefined;
    readonly dataFields:
        | { readonly count: number | undefined; readonly fields: readonly PivotDataField[] }
        | undefined;
    readonly pivotTableStyleInfo: PivotTableStyleInfo | undefined;
    readonly location: PivotLocation;
    /** 高级筛选。报表筛选区与手动隐藏的字段成员各自独立。 */
    readonly filters: PivotFilters | undefined;
    readonly formats:
        | { readonly count: number | undefined; readonly items: readonly PivotFormat[] }
        | undefined;
    readonly conditionalFormats:
        | { readonly count: number | undefined; readonly items: readonly PivotConditionalFormat[] }
        | undefined;
    readonly chartFormats:
        | { readonly count: number | undefined; readonly items: readonly PivotChartFormat[] }
        | undefined;
    readonly pivotHierarchies:
        | { readonly count: number | undefined; readonly items: readonly PivotHierarchy[] }
        | undefined;
    readonly rowHierarchiesUsage: PivotHierarchiesUsage | undefined;
    readonly colHierarchiesUsage: PivotHierarchiesUsage | undefined;
    readonly extLst: readonly PivotTableExtension[];
}

/**
 * 透视表的区域与行列偏移（§18.10.1.49）。ref 保留区域原文。
 * @public
 */
export interface PivotLocation {
    readonly ref: string;
    readonly firstHeaderRow: number;
    readonly firstDataRow: number;
    readonly firstDataCol: number;
    readonly rowPageCount: number | undefined;
    readonly colPageCount: number | undefined;
}

// 透视表定义的各直接子元素至多出现一次。
const ORDER = [
    'location',
    'pivotFields',
    'rowFields',
    'rowItems',
    'colFields',
    'colItems',
    'pageFields',
    'dataFields',
    'formats',
    'conditionalFormats',
    'chartFormats',
    'pivotHierarchies',
    'pivotTableStyleInfo',
    'filters',
    'rowHierarchiesUsage',
    'colHierarchiesUsage',
    'extLst',
];

function readLocation(tag: XmlStartTag, path: string, ctx: PartParseContext) {
    const ref = required(tag, path, 'ref', (raw) => {
        const parsed = parseLenientCellRange(raw);
        if (parsed === undefined) return undefined;
        if (parsed.hadAbsolute) {
            ctx.warn(
                'INVALID_VALUE',
                `Absolute cell reference ${JSON.stringify(raw)} on <location>/@ref in ${path}`,
                { element: 'location', attribute: 'ref', rawValue: raw },
            );
        }
        return raw;
    });
    return {
        ref,
        firstHeaderRow: required(tag, path, 'firstHeaderRow', parseUnsignedInt),
        firstDataRow: required(tag, path, 'firstDataRow', parseUnsignedInt),
        firstDataCol: required(tag, path, 'firstDataCol', parseUnsignedInt),
        rowPageCount: optional(tag, path, 'rowPageCount', parseUnsignedInt),
        colPageCount: optional(tag, path, 'colPageCount', parseUnsignedInt),
    };
}

export function parsePivotTablePart(part: Part): PivotTablePart {
    const path = part.path;
    const ctx = new PartParseContext(path);
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'pivotTableDefinition'))
            throw invalid(path, 'Expected <pivotTableDefinition>');
        const name = required(root, path, 'name', decodeXstring);
        const cacheId = required(root, path, 'cacheId', parseUnsignedInt);
        const dataCaption = required(root, path, 'dataCaption', decodeXstring);
        const attrs = readTableAttributes(root, path);
        let pivotFields: PivotTablePart['pivotFields'];
        let rowFields: PivotTablePart['rowFields'];
        let colFields: PivotTablePart['colFields'];
        let rowItems: PivotTablePart['rowItems'];
        let colItems: PivotTablePart['colItems'];
        let pageFields: PivotTablePart['pageFields'];
        let dataFields: PivotTablePart['dataFields'];
        let pivotTableStyleInfo: PivotTablePart['pivotTableStyleInfo'];
        let location: PivotLocation | undefined;
        let formats: PivotTablePart['formats'];
        let conditionalFormats: PivotTablePart['conditionalFormats'];
        let chartFormats: PivotTablePart['chartFormats'];
        let extLst: readonly PivotTableExtension[] = [];
        let filters: PivotFilters | undefined;
        let pivotHierarchies: PivotTablePart['pivotHierarchies'];
        let rowHierarchiesUsage: PivotHierarchiesUsage | undefined;
        let colHierarchiesUsage: PivotHierarchiesUsage | undefined;
        let last = -1;
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) return;
            const index = ORDER.indexOf(child.name);
            if (index <= last)
                throw invalid(
                    path,
                    `Unexpected or out-of-order <${child.name}> in <pivotTableDefinition>`,
                );
            last = index;
            switch (child.name) {
                case 'location':
                    location = readLocation(child, path, ctx);
                    checkLeaf(r, child, path);
                    break;
                case 'pivotFields':
                    pivotFields = readFields(r, child, path, 'pivotField', (field) =>
                        readField(r, field, path),
                    );
                    break;
                case 'rowFields':
                    rowFields = readFields(r, child, path, 'field', readLeaf(r, readAxisField));
                    break;
                case 'colFields':
                    colFields = readFields(r, child, path, 'field', readLeaf(r, readAxisField));
                    break;
                case 'rowItems':
                    rowItems = readItems(r, child, path, 'i', (i) => readAxisItem(r, i, path));
                    break;
                case 'colItems':
                    colItems = readItems(r, child, path, 'i', (i) => readAxisItem(r, i, path));
                    break;
                case 'pageFields':
                    pageFields = readFields(r, child, path, 'pageField', (field) => ({
                        ...readPageAttributes(field, path),
                        extLst: readFieldExtensions(r, field, path),
                    }));
                    break;
                case 'dataFields':
                    dataFields = readFields(r, child, path, 'dataField', (field) => ({
                        ...readDataAttributes(field, path),
                        extLst: readFieldExtensions(r, field, path),
                    }));
                    break;
                case 'pivotHierarchies':
                    pivotHierarchies = readPivotHierarchies(r, child, path);
                    break;
                case 'rowHierarchiesUsage':
                    rowHierarchiesUsage = readHierarchiesUsage(r, child, path);
                    break;
                case 'colHierarchiesUsage':
                    colHierarchiesUsage = readHierarchiesUsage(r, child, path);
                    break;
                case 'pivotTableStyleInfo':
                    pivotTableStyleInfo = readStyle(child, path);
                    checkLeaf(r, child, path);
                    break;
                case 'formats':
                    formats = readFormats(r, child, path);
                    break;
                case 'conditionalFormats':
                    conditionalFormats = readConditionalFormats(r, child, path);
                    break;
                case 'chartFormats':
                    chartFormats = readChartFormats(r, child, path);
                    break;
                case 'extLst':
                    extLst = readPivotTableExtensions(r, path, root.namespace, child.namespace);
                    break;
                case 'filters':
                    filters = readPivotFilters(r, child, path, ctx);
                    break;
            }
        });
        if (!location) throw invalid(path, 'Missing <location> in <pivotTableDefinition>');
        return {
            ...createXmlPartBase(part, bytes, ctx.diagnostics()),
            name,
            cacheId,
            dataCaption,
            ...attrs,
            pivotFields,
            rowFields,
            rowItems,
            colFields,
            colItems,
            pageFields,
            dataFields,
            pivotTableStyleInfo,
            location,
            formats,
            conditionalFormats,
            chartFormats,
            pivotHierarchies,
            filters,
            rowHierarchiesUsage,
            colHierarchiesUsage,
            extLst,
        };
    });
}

function checkLeaf(r: XmlReader, tag: XmlStartTag, path: string) {
    r.readChildren((nested) => {
        if (isSpreadsheetNs(nested.namespace))
            throw invalid(path, `Unexpected <${nested.name}> in <${tag.name}>`);
    });
}

function readLeaf<T>(r: XmlReader, read: (tag: XmlStartTag, path: string) => T) {
    return (tag: XmlStartTag, path: string) => {
        const result = read(tag, path);
        checkLeaf(r, tag, path);
        return result;
    };
}

function readEntries<T>(
    r: XmlReader,
    path: string,
    name: string,
    read: (child: XmlStartTag, path: string) => T,
) {
    const entries: T[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== name) throw invalid(path, `Expected <${name}>, got <${child.name}>`);
        entries.push(read(child, path));
    });
    if (!entries.length) throw invalid(path, `Expected at least one <${name}>`);
    return entries;
}

function readFields<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    name: string,
    read: (child: XmlStartTag, path: string) => T,
) {
    return {
        count: optional(tag, path, 'count', parseUnsignedInt),
        fields: readEntries(r, path, name, read),
    };
}

function readItems<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    name: string,
    read: (child: XmlStartTag, path: string) => T,
) {
    return {
        count: optional(tag, path, 'count', parseUnsignedInt),
        items: readEntries(r, path, name, read),
    };
}

function readAxisItem(r: XmlReader, tag: XmlStartTag, path: string): PivotAxisItem {
    const attrs = readAxisItemAttributes(tag, path);
    const x: { v: number | undefined }[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'x') throw invalid(path, 'Expected <x> in <i>');
        x.push(readAxisIndex(child, path));
        checkLeaf(r, child, path);
    });
    return { ...attrs, x };
}

function readField(r: XmlReader, tag: XmlStartTag, path: string): PivotField {
    const attrs = readFieldAttributes(tag, path);
    let items: PivotField['items'];
    let autoSortScope: PivotField['autoSortScope'];
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name === 'items' && !items && !autoSortScope && !extLst) {
            items = readItems(r, child, path, 'item', readLeaf(r, readFieldItem));
        } else if (child.name === 'autoSortScope' && !autoSortScope && !extLst) {
            autoSortScope = readAutoSortScope(r, path);
        } else if (child.name === 'extLst' && !extLst) {
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PIVOT_TABLE', path);
        } else throw invalid(path, `Unexpected <${child.name}> in <pivotField>`);
    });
    return { ...attrs, items, autoSortScope, extLst: extLst ?? [] };
}

function readAutoSortScope(r: XmlReader, path: string) {
    let pivotArea: PivotArea | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (pivotArea || child.name !== 'pivotArea')
            throw invalid(path, `Unexpected <${child.name}> in <autoSortScope>`);
        pivotArea = readPivotArea(r, child, path);
    });
    if (!pivotArea) throw invalid(path, 'Missing <pivotArea> in <autoSortScope>');
    return { pivotArea };
}

function readFieldExtensions(r: XmlReader, tag: XmlStartTag, path: string) {
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (extLst || child.name !== 'extLst')
            throw invalid(path, `Unexpected <${child.name}> in <${tag.name}>`);
        extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PIVOT_TABLE', path);
    });
    return extLst ?? [];
}
