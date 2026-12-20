import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { SPREADSHEET_STRICT_NS, isSpreadsheetTag } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnrestrictedXmlDouble,
    parseUnsignedByte,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import type {
    Connection,
    ConnectionDbPr,
    ConnectionOlapPr,
    ConnectionParameter,
    ConnectionParameters,
    ConnectionTextField,
    ConnectionTextFields,
    ConnectionTextPr,
    ConnectionWebPr,
    ConnectionWebTable,
    ConnectionWebTables,
    ConnectionsPart,
} from './model.js';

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

function readLeaf(r: XmlReader, tag: XmlStartTag, path: string) {
    if (r.readSimpleText() !== '') throw invalid(path, `Expected empty <${tag.name}>`);
}

function readDbPr(r: XmlReader, tag: XmlStartTag, path: string): ConnectionDbPr {
    const connection = xstring(tag, 'connection');
    if (connection === undefined) throw invalid(path, 'Missing connection on <dbPr>');
    readLeaf(r, tag, path);
    return {
        connection,
        command: xstring(tag, 'command'),
        serverCommand: xstring(tag, 'serverCommand'),
        commandType: uint(tag, path, 'commandType'),
    };
}

function readOlapPr(r: XmlReader, tag: XmlStartTag, path: string): ConnectionOlapPr {
    readLeaf(r, tag, path);
    return {
        local: bool(tag, path, 'local'),
        localConnection: xstring(tag, 'localConnection'),
        localRefresh: bool(tag, path, 'localRefresh'),
        sendLocale: bool(tag, path, 'sendLocale'),
        rowDrillCount: uint(tag, path, 'rowDrillCount'),
        serverFill: bool(tag, path, 'serverFill'),
        serverNumberFormat: bool(tag, path, 'serverNumberFormat'),
        serverFont: bool(tag, path, 'serverFont'),
        serverFontColor: bool(tag, path, 'serverFontColor'),
    };
}

function readTables(r: XmlReader, tag: XmlStartTag, path: string): ConnectionWebTables {
    const items: ConnectionWebTable[] = [];
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name === 'm') {
            items.push({ type: 'm' });
        } else if (child.name === 's') {
            const v = xstring(child, 'v');
            if (v === undefined) throw invalid(path, 'Missing v on <s>');
            items.push({ type: 's', v });
        } else if (child.name === 'x') {
            const v = uint(child, path, 'v');
            if (v === undefined) throw invalid(path, 'Missing v on <x>');
            items.push({ type: 'x', v });
        } else {
            throw invalid(path, `Unexpected <${child.name}> in <tables>`);
        }
        readLeaf(r, child, path);
    });
    if (!items.length) throw invalid(path, 'Empty <tables>');
    return { count: uint(tag, path, 'count'), items };
}

function readWebPr(r: XmlReader, tag: XmlStartTag, path: string): ConnectionWebPr {
    let tables: ConnectionWebTables | undefined;
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'tables' || tables)
            throw invalid(path, `Unexpected <${child.name}> in <webPr>`);
        tables = readTables(r, child, path);
    });
    return {
        xml: bool(tag, path, 'xml'),
        sourceData: bool(tag, path, 'sourceData'),
        parsePre: bool(tag, path, 'parsePre'),
        consecutive: bool(tag, path, 'consecutive'),
        firstRow: bool(tag, path, 'firstRow'),
        xl97: bool(tag, path, 'xl97'),
        textDates: bool(tag, path, 'textDates'),
        xl2000: bool(tag, path, 'xl2000'),
        url: xstring(tag, 'url'),
        post: xstring(tag, 'post'),
        htmlTables: bool(tag, path, 'htmlTables'),
        htmlFormat: choice(tag, path, 'htmlFormat', ['none', 'rtf', 'all']),
        editPage: xstring(tag, 'editPage'),
        tables,
    };
}

function readParameters(r: XmlReader, tag: XmlStartTag, path: string): ConnectionParameters {
    const items: ConnectionParameter[] = [];
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'parameter')
            throw invalid(path, `Unexpected <${child.name}> in <parameters>`);
        readLeaf(r, child, path);
        items.push({
            name: xstring(child, 'name'),
            sqlType: scalar(child, path, 'sqlType', parseSignedInt),
            parameterType: choice(child, path, 'parameterType', ['prompt', 'value', 'cell']),
            refreshOnChange: bool(child, path, 'refreshOnChange'),
            prompt: xstring(child, 'prompt'),
            boolean: bool(child, path, 'boolean'),
            double: scalar(child, path, 'double', parseUnrestrictedXmlDouble),
            integer: scalar(child, path, 'integer', parseSignedInt),
            string: xstring(child, 'string'),
            cell: xstring(child, 'cell'),
        });
    });
    if (!items.length) throw invalid(path, 'Empty <parameters>');
    return { count: uint(tag, path, 'count'), items };
}

function readField(r: XmlReader, tag: XmlStartTag, path: string): ConnectionTextField {
    r.readChildren((child) => {
        if (child.namespace === tag.namespace)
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
        if (child.namespace !== tag.namespace) return;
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
    // Excel 会同时写出 fileType 和 codePage。
    if (fileType !== undefined && characterSet !== undefined)
        throw invalid(path, 'fileType conflicts with characterSet');
    let textFields: ConnectionTextFields | undefined;
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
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
    let dbPr: ConnectionDbPr | undefined;
    let olapPr: ConnectionOlapPr | undefined;
    let webPr: ConnectionWebPr | undefined;
    let textPr: ConnectionTextPr | undefined;
    let parameters: ConnectionParameters | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let last = -1;
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        const index = SECTIONS.indexOf(child.name);
        if (index <= last)
            throw invalid(path, `Unexpected or out-of-order <${child.name}> in <connection>`);
        last = index;
        if (child.name === 'dbPr') dbPr = readDbPr(r, child, path);
        if (child.name === 'olapPr') olapPr = readOlapPr(r, child, path);
        if (child.name === 'webPr') webPr = readWebPr(r, child, path);
        if (child.name === 'textPr') textPr = readTextPr(r, child, path);
        if (child.name === 'parameters') parameters = readParameters(r, child, path);
        if (child.name === 'extLst')
            extLst = readExtLst(r, (ns) => ns === tag.namespace, 'INVALID_CONNECTIONS', path);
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
        reconnectionMethod: uint(tag, path, 'reconnectionMethod'),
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
        uid: readRevisionUid(tag, path, 'INVALID_CONNECTIONS'),
        dbPr,
        olapPr,
        webPr,
        textPr,
        parameters,
        extLst,
    };
}

export function parseConnectionsPart(part: Part): ConnectionsPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'connections')) throw invalid(path, 'Expected <connections>');
        const connections: Connection[] = [];
        const ids = new Set<number>();
        const names = new Set<string>();
        r.readChildren((child) => {
            if (child.namespace !== root.namespace) return;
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
        return {
            ...createXmlPartBase(part, bytes),
            connections,
        };
    });
}
