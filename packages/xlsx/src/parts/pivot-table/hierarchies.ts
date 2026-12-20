import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { type UnknownExtension, readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import { readList } from '../shared/pivot-area.js';
import { invalid, optional, required } from '../shared/pivot-attributes.js';

/**
 * OLAP 成员属性（ECMA-376 Part 1 §18.10.1.57）。位置和长度均来自文件，不从名称拆分。
 * @public
 */
export interface PivotMemberProperty {
    readonly field: number;
    readonly name: string | undefined;
    readonly showCell: boolean | undefined;
    readonly showTip: boolean | undefined;
    readonly showAsCaption: boolean | undefined;
    readonly nameLen: number | undefined;
    readonly pPos: number | undefined;
    readonly pLen: number | undefined;
    readonly level: number | undefined;
}

/**
 * 一组层次成员（§18.10.1.55–56）。省略 level 时不假设成员位于同一级。
 * @public
 */
export interface PivotMembers {
    readonly count: number | undefined;
    readonly level: number | undefined;
    readonly items: readonly { readonly name: string }[];
}

/**
 * x14 层次扩展（[MS-XLSX] §2.6.47）。保留 ignore 的声明，不删除宿主层次。
 * @public
 */
export interface X14PivotHierarchyExtension {
    readonly type: 'pivotHierarchy';
    readonly uri: string;
    readonly ignore: boolean | undefined;
}

/**
 * 透视表中的 OLAP 层次（§18.10.1.72），按声明顺序保留各组成员，不计算可见项。
 * @public
 */
export interface PivotHierarchy {
    readonly outline: boolean | undefined;
    readonly multipleItemSelectionAllowed: boolean | undefined;
    readonly subtotalTop: boolean | undefined;
    readonly showInFieldList: boolean | undefined;
    readonly dragToRow: boolean | undefined;
    readonly dragToCol: boolean | undefined;
    readonly dragToPage: boolean | undefined;
    readonly dragToData: boolean | undefined;
    readonly dragOff: boolean | undefined;
    readonly includeNewItemsInFilter: boolean | undefined;
    readonly caption: string | undefined;
    readonly mps:
        | { readonly count: number | undefined; readonly items: readonly PivotMemberProperty[] }
        | undefined;
    readonly members: readonly PivotMembers[];
    readonly extLst: readonly (X14PivotHierarchyExtension | UnknownExtension)[];
}

/**
 * 行轴或列轴上的层次引用（§18.10.1.15–16、§18.10.1.82–83），保留数据层次的 -2 等有符号值。
 * @public
 */
export interface PivotHierarchiesUsage {
    readonly count: number | undefined;
    readonly items: readonly { readonly hierarchyUsage: number }[];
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

function readHierarchyList<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    name: string,
    read: (item: XmlStartTag) => T,
) {
    const count = tag.attr('count');
    if (count !== undefined && count.trim() !== trimXmlWs(count))
        throw invalid(path, `Invalid count on <${tag.name}>`);
    return readList(r, tag, path, name, read);
}

function readLeaf(r: XmlReader, tag: XmlStartTag, path: string) {
    r.readChildren((child) => {
        if (
            child.namespace === 'http://schemas.openxmlformats.org/markup-compatibility/2006' &&
            child.name === 'AlternateContent'
        )
            return;
        throw invalid(path, `Unexpected <${child.name}> in <${tag.name}>`);
    });
}

function readMemberProperty(r: XmlReader, tag: XmlStartTag, path: string): PivotMemberProperty {
    const prop = {
        field: required(tag, path, 'field', uint),
        name: optional(tag, path, 'name', decodeXstring),
        showCell: optional(tag, path, 'showCell', booleanValue),
        showTip: optional(tag, path, 'showTip', booleanValue),
        showAsCaption: optional(tag, path, 'showAsCaption', booleanValue),
        nameLen: optional(tag, path, 'nameLen', uint),
        pPos: optional(tag, path, 'pPos', uint),
        pLen: optional(tag, path, 'pLen', uint),
        level: optional(tag, path, 'level', uint),
    };
    if (
        prop.name !== undefined &&
        (prop.nameLen === undefined || prop.pPos === undefined || prop.pLen === undefined)
    )
        throw invalid(path, 'Missing nameLen, pPos or pLen for named <mp>');
    readLeaf(r, tag, path);
    return prop;
}

function readHierarchyExtensions(r: XmlReader, path: string) {
    let seen = false;
    return readExtLst<X14PivotHierarchyExtension>(
        r,
        isSpreadsheetNs,
        'INVALID_PIVOT_TABLE',
        path,
        (reader, _tag, uri) => {
            if (uri?.toUpperCase() !== '{F1805F06-0CD304483-9156-8803C3D141DF}') return undefined;
            if (seen) throw invalid(path, 'Duplicate x14:pivotHierarchy');
            seen = true;
            return readExtensionChild<X14PivotHierarchyExtension>(
                reader,
                X14,
                'pivotHierarchy',
                path,
                (child) => {
                    const ignore = optional(child, path, 'ignore', booleanValue);
                    readLeaf(reader, child, path);
                    return { type: 'pivotHierarchy', uri, ignore };
                },
                'INVALID_PIVOT_TABLE',
            );
        },
    );
}

function readHierarchy(r: XmlReader, tag: XmlStartTag, path: string): PivotHierarchy {
    const flag = (key: string) => optional(tag, path, key, booleanValue);
    const attributes = {
        outline: flag('outline'),
        multipleItemSelectionAllowed: flag('multipleItemSelectionAllowed'),
        subtotalTop: flag('subtotalTop'),
        showInFieldList: flag('showInFieldList'),
        dragToRow: flag('dragToRow'),
        dragToCol: flag('dragToCol'),
        dragToPage: flag('dragToPage'),
        dragToData: flag('dragToData'),
        dragOff: flag('dragOff'),
        includeNewItemsInFilter: flag('includeNewItemsInFilter'),
        caption: optional(tag, path, 'caption', decodeXstring),
    };
    let mps: PivotHierarchy['mps'];
    const members: PivotMembers[] = [];
    let extLst: PivotHierarchy['extLst'] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (extLst)
            throw invalid(path, `Unexpected <${child.name}> after <extLst> in <pivotHierarchy>`);
        if (child.name === 'mps' && !mps && !members.length) {
            mps = readHierarchyList(r, child, path, 'mp', (mp) => readMemberProperty(r, mp, path));
        } else if (child.name === 'members') {
            members.push({
                level: optional(child, path, 'level', uint),
                ...readHierarchyList(r, child, path, 'member', (item) => {
                    const name = required(item, path, 'name', decodeXstring);
                    readLeaf(r, item, path);
                    return { name };
                }),
            });
        } else if (child.name === 'extLst') {
            extLst = readHierarchyExtensions(r, path);
        } else throw invalid(path, `Unexpected <${child.name}> in <pivotHierarchy>`);
    });
    if (extLst?.some((ext) => ext.type === 'pivotHierarchy')) {
        // [MS-XLSX] §2.6.47 的宿主互斥声明。跨缓存的字段配对不在此处检查。
        if (mps || members.length)
            throw invalid(path, 'Members or member properties conflict with x14:pivotHierarchy');
        for (const key of [
            'caption',
            'multipleItemSelectionAllowed',
            'outline',
            'showInFieldList',
            'subtotalTop',
        ] as const) {
            if (attributes[key] !== undefined)
                throw invalid(path, `Unexpected ${key} with x14:pivotHierarchy`);
        }
    }
    return { ...attributes, mps, members, extLst: extLst ?? [] };
}

export function readPivotHierarchies(r: XmlReader, tag: XmlStartTag, path: string) {
    return readHierarchyList(r, tag, path, 'pivotHierarchy', (item) =>
        readHierarchy(r, item, path),
    );
}

export function readHierarchiesUsage(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
): PivotHierarchiesUsage {
    const itemName = tag.name === 'rowHierarchiesUsage' ? 'rowHierarchyUsage' : 'colHierarchyUsage';
    const seen = new Set<number>();
    return readHierarchyList(r, tag, path, itemName, (item) => {
        const hierarchyUsage = required(item, path, 'hierarchyUsage', int);
        if (seen.has(hierarchyUsage))
            throw invalid(path, `Duplicate hierarchyUsage ${hierarchyUsage} in <${tag.name}>`);
        seen.add(hierarchyUsage);
        readLeaf(r, item, path);
        return { hierarchyUsage };
    });
}
