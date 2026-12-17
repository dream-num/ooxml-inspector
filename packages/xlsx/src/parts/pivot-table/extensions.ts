import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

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

/** 透视表定义的根级扩展。
 * @public
 */
export type PivotTableExtension =
    | X14PivotTableDefinitionExtension
    | PivotTableDefinition16Extension
    | UnknownExtension;

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_PIVOT_TABLE', `${reason} in ${path}`, { path });
}

function flag(tag: XmlStartTag, path: string, name: string) {
    const raw = tag.attr(name);
    if (raw === undefined) return;
    const value = parseXmlBoolean(raw);
    if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`);
    return value;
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

export function readPivotTableExtensions(
    r: XmlReader,
    path: string,
): readonly PivotTableExtension[] {
    const code = 'INVALID_PIVOT_TABLE';
    return readExtLst<PivotTableExtension>(r, isSpreadsheetNs, code, path, (reader, _tag, uri) => {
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
