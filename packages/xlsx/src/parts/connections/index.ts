import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import {
    SPREADSHEET_STRICT_NS,
    isSpreadsheetNs,
    isSpreadsheetTag,
} from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseUnsignedByte,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import type {
    Connection,
    ConnectionTextField,
    ConnectionTextFields,
    ConnectionTextPr,
    ConnectionsPart,
} from './model.js';

const XR16 = 'http://schemas.microsoft.com/office/spreadsheetml/2017/revision16';
const SECTIONS = ['dbPr', 'olapPr', 'webPr', 'textPr', 'parameters', 'extLst'];

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_CONNECTIONS', `${reason} in ${path}`, { path });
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

function byte(tag: XmlStartTag, path: string, name: string) {
    return scalar(tag, path, name, parseUnsignedByte);
}

function choice<T extends string>(
    tag: XmlStartTag,
    path: string,
    name: string,
    values: readonly T[],
) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const value = values.find((v) => v === raw);
    if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`);
    return value;
}

function xstring(tag: XmlStartTag, name: string) {
    const raw = tag.attr(name);
    return raw === undefined ? undefined : decodeXstring(raw);
}

function separator(tag: XmlStartTag, path: string, name: string) {
    const value = xstring(tag, name);
    if (value !== undefined && Array.from(value).length !== 1)
        throw invalid(path, `Expected a single character for ${name}`);
    return value;
}

function readField(r: XmlReader, tag: XmlStartTag, path: string): ConnectionTextField {
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace))
            throw invalid(path, `Unexpected <${child.name}> in <textField>`);
    });
    return {
        type: choice(tag, path, 'type', [
            'general',
            'text',
            'MDY',
            'DMY',
            'YMD',
            'MYD',
            'DYM',
            'YDM',
            'skip',
            'EMD',
        ]),
        position: uint(tag, path, 'position'),
    };
}

function readFields(r: XmlReader, tag: XmlStartTag, path: string): ConnectionTextFields {
    const fields: ConnectionTextField[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'textField')
            throw invalid(path, `Unexpected <${child.name}> in <textFields>`);
        fields.push(readField(r, child, path));
    });
    if (!fields.length) throw invalid(path, 'Missing <textField> in <textFields>');
    return { count: uint(tag, path, 'count'), fields };
}

function readTextPr(r: XmlReader, tag: XmlStartTag, path: string): ConnectionTextPr {
    const fileType = choice(tag, path, 'fileType', ['mac', 'win', 'dos', 'lin', 'other']);
    const codePage = uint(tag, path, 'codePage');
    const characterSet = tag.attr('characterSet');
    if (codePage !== undefined && tag.namespace === SPREADSHEET_STRICT_NS)
        throw invalid(path, 'codePage is Transitional only');
    // Part 4 §15.6.1 允许 characterSet 和 codePage 并存，保留两项声明。
    if (fileType !== undefined && (characterSet !== undefined || codePage !== undefined))
        throw invalid(path, 'fileType conflicts with characterSet or codePage');
    let textFields: ConnectionTextFields | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'textFields' || textFields)
            throw invalid(path, `Unexpected <${child.name}> in <textPr>`);
        textFields = readFields(r, child, path);
    });
    return {
        prompt: bool(tag, path, 'prompt'),
        fileType,
        codePage,
        characterSet,
        firstRow: uint(tag, path, 'firstRow'),
        sourceFile: xstring(tag, 'sourceFile'),
        delimited: bool(tag, path, 'delimited'),
        decimal: separator(tag, path, 'decimal'),
        thousands: separator(tag, path, 'thousands'),
        tab: bool(tag, path, 'tab'),
        space: bool(tag, path, 'space'),
        comma: bool(tag, path, 'comma'),
        semicolon: bool(tag, path, 'semicolon'),
        consecutive: bool(tag, path, 'consecutive'),
        qualifier: choice(tag, path, 'qualifier', ['doubleQuote', 'singleQuote', 'none']),
        delimiter: separator(tag, path, 'delimiter'),
        textFields,
    };
}

function readConnection(r: XmlReader, tag: XmlStartTag, path: string): Connection {
    const id = uint(tag, path, 'id');
    const refreshedVersion = byte(tag, path, 'refreshedVersion');
    if (id === undefined || refreshedVersion === undefined)
        throw invalid(path, 'Missing id or refreshedVersion on <connection>');
    const reconnectionMethod = uint(tag, path, 'reconnectionMethod');
    if (reconnectionMethod !== undefined && (reconnectionMethod < 1 || reconnectionMethod > 3))
        throw invalid(path, 'Invalid reconnectionMethod');
    let textPr: ConnectionTextPr | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let last = -1;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        const index = SECTIONS.indexOf(child.name);
        if (index <= last)
            throw invalid(path, `Unexpected or out-of-order <${child.name}> in <connection>`);
        last = index;
        if (child.name === 'textPr') textPr = readTextPr(r, child, path);
        if (child.name === 'extLst')
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_CONNECTIONS', path);
    });
    return {
        id,
        sourceFile: xstring(tag, 'sourceFile'),
        odcFile: xstring(tag, 'odcFile'),
        keepAlive: bool(tag, path, 'keepAlive'),
        interval: uint(tag, path, 'interval'),
        name: xstring(tag, 'name'),
        description: xstring(tag, 'description'),
        // MS-XLSX §2.6.91 还使用 100–103 等类型码，按 unsignedInt 保留。
        type: uint(tag, path, 'type'),
        reconnectionMethod,
        refreshedVersion,
        minRefreshableVersion: byte(tag, path, 'minRefreshableVersion'),
        savePassword: bool(tag, path, 'savePassword'),
        new: bool(tag, path, 'new'),
        deleted: bool(tag, path, 'deleted'),
        onlyUseConnectionFile: bool(tag, path, 'onlyUseConnectionFile'),
        background: bool(tag, path, 'background'),
        refreshOnLoad: bool(tag, path, 'refreshOnLoad'),
        saveData: bool(tag, path, 'saveData'),
        credentials: choice(tag, path, 'credentials', ['integrated', 'none', 'stored', 'prompt']),
        singleSignOnId: xstring(tag, 'singleSignOnId'),
        uid: tag.attr('uid', XR16),
        textPr,
        extLst,
    };
}

export function parseConnectionsPart(part: Part): ConnectionsPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        if (!isSpreadsheetTag(r.readRoot(), 'connections'))
            throw invalid(path, 'Expected <connections>');
        const connections: Connection[] = [];
        const ids = new Set<number>();
        const names = new Set<string>();
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) return;
            if (child.name !== 'connection')
                throw invalid(path, `Unexpected <${child.name}> in <connections>`);
            const entry = readConnection(r, child, path);
            if (ids.has(entry.id)) throw invalid(path, 'Duplicate connection id');
            ids.add(entry.id);
            if (entry.name !== undefined) {
                if (names.has(entry.name)) throw invalid(path, 'Duplicate connection name');
                names.add(entry.name);
            }
            connections.push(entry);
        });
        if (!connections.length) throw invalid(path, 'Missing <connection> in <connections>');
        return { path, rawPart: part, xmlDocument: createLazyXmlDocument(bytes), connections };
    });
}
