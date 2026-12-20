import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { parseCellRef } from '../../common/cell-ref.js';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import type {
    SingleXmlCell,
    SingleXmlCellsPart,
    XmlCellPr,
    XmlMap,
    XmlMapDataBinding,
    XmlMapSchema,
    XmlMapsPart,
    XmlPr,
} from './model.js';

class MappingReader {
    private readonly ns: string | undefined;
    constructor(
        readonly r: XmlReader,
        readonly path: string,
        readonly code: 'INVALID_XML_MAPS' | 'INVALID_SINGLE_XML_CELLS',
        root: XmlStartTag,
    ) {
        this.ns = root.namespace;
        const expected = code === 'INVALID_XML_MAPS' ? 'MapInfo' : 'singleXmlCells';
        if (!isSpreadsheetNs(this.ns) || root.name !== expected)
            this.invalid(`Expected <${expected}>`);
    }
    invalid(reason: string): never {
        throw new XlsxError(this.code, `${reason} in ${this.path}`, { path: this.path });
    }
    unexpected(child: XmlStartTag): never {
        return this.invalid(`Unexpected <${child.name}>`);
    }
    required(tag: XmlStartTag, key: string) {
        return tag.attr(key) ?? this.invalid(`Missing ${key} on <${tag.name}>`);
    }
    value<T>(tag: XmlStartTag, key: string, parse: (v: string) => T | undefined) {
        const value = trimXmlWs(this.required(tag, key));
        const parsed = value.trim() === value ? parse(value) : undefined;
        return parsed ?? this.invalid(`Invalid ${key} on <${tag.name}>`);
    }
    uint(tag: XmlStartTag, key: string) {
        return this.value(tag, key, parseUnsignedInt);
    }
    children(visit: (child: XmlStartTag) => void) {
        this.r.readChildren((child) => {
            if (child.namespace === this.ns) visit(child);
            else if (isSpreadsheetNs(child.namespace)) this.unexpected(child);
        });
    }
    // Schema 和 DataBinding 的通配载荷不参与 SpreadsheetML 遍历。
    payload() {
        let seen = false;
        this.r.readChildren((child) => {
            if (seen) this.unexpected(child);
            seen = true;
        });
    }
    withExtensions(visit?: (child: XmlStartTag) => void) {
        let extLst: readonly UnknownExtension[] | undefined;
        this.children((child) => {
            if (extLst) this.unexpected(child);
            if (child.name === 'extLst') {
                extLst = readExtLst(
                    this.r,
                    (ns) => {
                        if (isSpreadsheetNs(ns) && ns !== this.ns)
                            this.invalid('Mixed SpreadsheetML namespaces');
                        return ns === this.ns;
                    },
                    this.code,
                    this.path,
                );
            } else if (visit) visit(child);
            else this.unexpected(child);
        });
        return extLst ?? [];
    }
    unique<T>(ids: Set<T>, value: T, key: string) {
        if (ids.has(value)) this.invalid(`Duplicate ${key}`);
        ids.add(value);
    }
}

function readBinding(reader: MappingReader, tag: XmlStartTag): XmlMapDataBinding {
    const FileBinding =
        tag.attr('FileBinding') === undefined
            ? undefined
            : reader.value(tag, 'FileBinding', parseXmlBoolean);
    const ConnectionID =
        tag.attr('ConnectionID') === undefined ? undefined : reader.uint(tag, 'ConnectionID');
    const FileBindingName = tag.attr('FileBindingName');
    if (
        FileBinding
            ? ConnectionID === undefined
            : ConnectionID !== undefined || FileBindingName !== undefined
    )
        reader.invalid('Inconsistent FileBinding, ConnectionID and FileBindingName');
    const DataBindingLoadMode = reader.uint(tag, 'DataBindingLoadMode');
    reader.payload();
    return {
        DataBindingName: tag.attr('DataBindingName'),
        FileBinding,
        ConnectionID,
        FileBindingName,
        DataBindingLoadMode,
    };
}

function readMap(reader: MappingReader, tag: XmlStartTag): XmlMap {
    const attrs = {
        ID: reader.uint(tag, 'ID'),
        Name: reader.required(tag, 'Name'),
        RootElement: reader.required(tag, 'RootElement'),
        SchemaID: reader.required(tag, 'SchemaID'),
        ShowImportExportValidationErrors: reader.value(
            tag,
            'ShowImportExportValidationErrors',
            parseXmlBoolean,
        ),
        AutoFit: reader.value(tag, 'AutoFit', parseXmlBoolean),
        Append: reader.value(tag, 'Append', parseXmlBoolean),
        PreserveSortAFLayout: reader.value(tag, 'PreserveSortAFLayout', parseXmlBoolean),
        PreserveFormat: reader.value(tag, 'PreserveFormat', parseXmlBoolean),
    };
    let DataBinding: XmlMapDataBinding | undefined;
    reader.children((child) => {
        if (child.name !== 'DataBinding' || DataBinding) reader.unexpected(child);
        DataBinding = readBinding(reader, child);
    });
    return { ...attrs, DataBinding };
}

export function parseXmlMapsPart(part: Part): XmlMapsPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const reader = new MappingReader(r, part.path, 'INVALID_XML_MAPS', root);
        const SelectionNamespaces = reader.required(root, 'SelectionNamespaces');
        const schemas: XmlMapSchema[] = [];
        const maps: XmlMap[] = [];
        const schemaIds = new Set<string>();
        const bindingNames = new Set<string>();
        const fileNames = new Set<string>();
        reader.children((tag) => {
            if (tag.name === 'Schema' && !maps.length) {
                const ID = reader.required(tag, 'ID');
                reader.unique(schemaIds, ID, 'Schema ID');
                const language = tag.attr('SchemaLanguage');
                schemas.push({
                    ID,
                    SchemaRef: tag.attr('SchemaRef'),
                    Namespace: tag.attr('Namespace'),
                    SchemaLanguage:
                        language === undefined
                            ? undefined
                            : trimXmlWs(language).replace(/[ \t\r\n]+/g, ' '),
                });
                reader.payload();
            } else if (tag.name === 'Map' && schemas.length) {
                const map = readMap(reader, tag);
                const binding = map.DataBinding;
                if (binding?.DataBindingName !== undefined)
                    reader.unique(bindingNames, binding.DataBindingName, 'DataBindingName');
                if (binding?.FileBindingName !== undefined)
                    reader.unique(fileNames, binding.FileBindingName, 'FileBindingName');
                maps.push(map);
            } else reader.unexpected(tag);
        });
        if (!maps.length) reader.invalid('Expected Schema and Map in MapInfo');
        return { ...createXmlPartBase(part, bytes), SelectionNamespaces, schemas, maps };
    });
}

function readProperties(reader: MappingReader, tag: XmlStartTag): XmlCellPr {
    const id = reader.uint(tag, 'id');
    const raw = tag.attr('uniqueName');
    let xmlPr: XmlPr | undefined;
    const extLst = reader.withExtensions((child) => {
        if (child.name !== 'xmlPr' || xmlPr) reader.unexpected(child);
        xmlPr = {
            mapId: reader.uint(child, 'mapId'),
            xpath: decodeXstring(reader.required(child, 'xpath')),
            xmlDataType: reader.required(child, 'xmlDataType'),
            extLst: reader.withExtensions(),
        };
    });
    return {
        id,
        uniqueName: raw === undefined ? undefined : decodeXstring(raw),
        xmlPr: xmlPr ?? reader.invalid('Missing xmlPr on xmlCellPr'),
        extLst,
    };
}

export function parseSingleXmlCellsPart(part: Part): SingleXmlCellsPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const reader = new MappingReader(r, part.path, 'INVALID_SINGLE_XML_CELLS', r.readRoot());
        const singleXmlCells: SingleXmlCell[] = [];
        const ids = new Set<number>();
        reader.children((tag) => {
            if (tag.name !== 'singleXmlCell') reader.unexpected(tag);
            const id = reader.uint(tag, 'id');
            reader.unique(ids, id, 'singleXmlCell id');
            const ref = reader.required(tag, 'r');
            if (!parseCellRef(ref))
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid r on <singleXmlCell> in ${part.path}`,
                    { path: part.path, cellRef: ref },
                );
            const connectionId = reader.uint(tag, 'connectionId');
            let xmlCellPr: XmlCellPr | undefined;
            const extLst = reader.withExtensions((child) => {
                if (child.name !== 'xmlCellPr' || xmlCellPr) reader.unexpected(child);
                xmlCellPr = readProperties(reader, child);
            });
            singleXmlCells.push({
                id,
                r: ref,
                connectionId,
                xmlCellPr: xmlCellPr ?? reader.invalid('Missing xmlCellPr on singleXmlCell'),
                extLst,
            });
        });
        if (!singleXmlCells.length) reader.invalid('Expected at least one singleXmlCell');
        return { ...createXmlPartBase(part, bytes), singleXmlCells };
    });
}
