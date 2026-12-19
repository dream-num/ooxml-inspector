import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseUnsignedByte,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import { type SortState, readSortState } from '../worksheet/auto-filter.js';
import type {
    QueryTableDeletedField,
    QueryTableDeletedFields,
    QueryTableField,
    QueryTableFields,
    QueryTablePart,
    QueryTableRefresh,
} from './model.js';

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_QUERY_TABLE', `${reason} in ${path}`, { path });
}

function required(tag: XmlStartTag, path: string, name: string) {
    const value = tag.attr(name);
    if (value === undefined) throw invalid(path, `Missing ${name} on <${tag.name}>`);
    return value;
}

function scalar<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (s: string) => T | undefined,
) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const value = trimXmlWs(raw);
    const parsed = value === value.trim() ? parse(value) : undefined;
    if (parsed === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`);
    return parsed;
}

function bool(tag: XmlStartTag, path: string, name: string) {
    return scalar(tag, path, name, parseXmlBoolean);
}

function uint(tag: XmlStartTag, path: string, name: string) {
    return scalar(tag, path, name, parseUnsignedInt);
}

function requiredId(tag: XmlStartTag, path: string, name: string) {
    const value = uint(tag, path, name);
    if (value === undefined) throw invalid(path, `Missing ${name} on <${tag.name}>`);
    return value;
}

// 各子区块至多出现一次。集合内可重复的字段由对应的读取器处理。
function sequence(
    r: XmlReader,
    path: string,
    order: readonly string[],
    visit: (child: XmlStartTag) => void,
) {
    let last = -1;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        const index = order.indexOf(child.name);
        if (index <= last) throw invalid(path, `Unexpected or out-of-order <${child.name}>`);
        last = index;
        visit(child);
    });
}

function readField(r: XmlReader, tag: XmlStartTag, path: string): QueryTableField {
    const id = requiredId(tag, path, 'id');
    const name = tag.attr('name');
    const dataBound = bool(tag, path, 'dataBound');
    const clipped = bool(tag, path, 'clipped');
    const rowNumbers = bool(tag, path, 'rowNumbers');
    const fillFormulas = bool(tag, path, 'fillFormulas');
    // MS-OI29500 §2.1.827，dataBound 省略时仅在组合校验中按 true 处理。
    if (dataBound === false ? clipped || rowNumbers : fillFormulas)
        throw invalid(path, `Inconsistent dataBound flags on <queryTableField> ${id}`);
    let extLst: readonly UnknownExtension[] = [];
    sequence(r, path, ['extLst'], () => {
        extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_QUERY_TABLE', path);
    });
    return {
        id,
        name: name === undefined ? undefined : decodeXstring(name),
        dataBound,
        clipped,
        rowNumbers,
        fillFormulas,
        tableColumnId: uint(tag, path, 'tableColumnId'),
        extLst,
    };
}

function readFields(r: XmlReader, tag: XmlStartTag, path: string): QueryTableFields {
    const fields: QueryTableField[] = [];
    const ids = new Set<number>();
    const names = new Set<string>();
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'queryTableField')
            throw invalid(path, `Unexpected <${child.name}> in <queryTableFields>`);
        const field = readField(r, child, path);
        if (ids.has(field.id)) throw invalid(path, 'Duplicate query table field id');
        ids.add(field.id);
        if (field.name !== undefined) {
            if (names.has(field.name)) throw invalid(path, 'Duplicate query table field name');
            names.add(field.name);
        }
        fields.push(field);
    });
    return { count: uint(tag, path, 'count'), fields };
}

function readDeletedFields(r: XmlReader, tag: XmlStartTag, path: string): QueryTableDeletedFields {
    const fields: QueryTableDeletedField[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'deletedField')
            throw invalid(path, `Unexpected <${child.name}> in <queryTableDeletedFields>`);
        fields.push({ name: decodeXstring(required(child, path, 'name')) });
        r.readChildren((nested) => {
            if (isSpreadsheetNs(nested.namespace))
                throw invalid(path, `Unexpected <${nested.name}> in <deletedField>`);
        });
    });
    if (!fields.length) throw invalid(path, 'Missing <deletedField> in <queryTableDeletedFields>');
    return { count: uint(tag, path, 'count'), fields };
}

function readRefresh(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    ctx: PartParseContext,
): QueryTableRefresh {
    let queryTableFields: QueryTableFields | undefined;
    let queryTableDeletedFields: QueryTableDeletedFields | undefined;
    let sortState: SortState | undefined;
    let extLst: readonly UnknownExtension[] = [];
    sequence(
        r,
        path,
        ['queryTableFields', 'queryTableDeletedFields', 'sortState', 'extLst'],
        (child) => {
            switch (child.name) {
                case 'queryTableFields':
                    queryTableFields = readFields(r, child, path);
                    break;
                case 'queryTableDeletedFields':
                    queryTableDeletedFields = readDeletedFields(r, child, path);
                    break;
                case 'sortState':
                    sortState = readSortState(r, child, path, 'INVALID_QUERY_TABLE', ctx);
                    break;
                case 'extLst':
                    extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_QUERY_TABLE', path);
                    break;
            }
        },
    );
    if (!queryTableFields) throw invalid(path, 'Missing <queryTableFields> in <queryTableRefresh>');
    return {
        preserveSortFilterLayout: bool(tag, path, 'preserveSortFilterLayout'),
        fieldIdWrapped: bool(tag, path, 'fieldIdWrapped'),
        headersInLastRefresh: bool(tag, path, 'headersInLastRefresh'),
        minimumVersion: scalar(tag, path, 'minimumVersion', parseUnsignedByte),
        nextId: uint(tag, path, 'nextId'),
        unboundColumnsLeft: uint(tag, path, 'unboundColumnsLeft'),
        unboundColumnsRight: uint(tag, path, 'unboundColumnsRight'),
        queryTableFields,
        queryTableDeletedFields,
        sortState,
        extLst,
    };
}

export function parseQueryTablePart(part: Part): QueryTablePart {
    const path = part.path;
    const ctx = new PartParseContext(path);
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const tag = r.readRoot();
        if (!isSpreadsheetTag(tag, 'queryTable')) throw invalid(path, 'Expected <queryTable>');
        const name = decodeXstring(required(tag, path, 'name'));
        const connectionId = requiredId(tag, path, 'connectionId');
        const growShrinkType = tag.attr('growShrinkType');
        if (
            growShrinkType !== undefined &&
            growShrinkType !== 'insertDelete' &&
            growShrinkType !== 'insertClear' &&
            growShrinkType !== 'overwriteClear'
        )
            throw invalid(path, 'Invalid growShrinkType on <queryTable>');
        const backgroundRefresh = bool(tag, path, 'backgroundRefresh');
        const firstBackgroundRefresh = bool(tag, path, 'firstBackgroundRefresh');
        if (firstBackgroundRefresh && backgroundRefresh === false)
            throw invalid(path, 'firstBackgroundRefresh requires backgroundRefresh');
        let queryTableRefresh: QueryTableRefresh | undefined;
        let extLst: readonly UnknownExtension[] = [];
        sequence(r, path, ['queryTableRefresh', 'extLst'], (child) => {
            if (child.name === 'queryTableRefresh')
                queryTableRefresh = readRefresh(r, child, path, ctx);
            else extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_QUERY_TABLE', path);
        });
        return {
            ...createXmlPartBase(part, bytes, ctx.diagnostics()),
            name,
            uid: readRevisionUid(tag, path, 'INVALID_QUERY_TABLE'),
            connectionId,
            growShrinkType,
            autoFormatId: uint(tag, path, 'autoFormatId'),
            backgroundRefresh,
            firstBackgroundRefresh,
            headers: bool(tag, path, 'headers'),
            rowNumbers: bool(tag, path, 'rowNumbers'),
            disableRefresh: bool(tag, path, 'disableRefresh'),
            refreshOnLoad: bool(tag, path, 'refreshOnLoad'),
            fillFormulas: bool(tag, path, 'fillFormulas'),
            removeDataOnSave: bool(tag, path, 'removeDataOnSave'),
            disableEdit: bool(tag, path, 'disableEdit'),
            preserveFormatting: bool(tag, path, 'preserveFormatting'),
            adjustColumnWidth: bool(tag, path, 'adjustColumnWidth'),
            intermediate: bool(tag, path, 'intermediate'),
            applyNumberFormats: bool(tag, path, 'applyNumberFormats'),
            applyBorderFormats: bool(tag, path, 'applyBorderFormats'),
            applyFontFormats: bool(tag, path, 'applyFontFormats'),
            applyPatternFormats: bool(tag, path, 'applyPatternFormats'),
            applyAlignmentFormats: bool(tag, path, 'applyAlignmentFormats'),
            applyWidthHeightFormats: bool(tag, path, 'applyWidthHeightFormats'),
            queryTableRefresh,
            extLst,
        };
    });
}
