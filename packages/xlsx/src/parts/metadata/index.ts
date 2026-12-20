import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parsePositiveUnsignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { type MdxMetadata, readMdxMetadata, requiredIndex } from './mdx.js';

const RICH_VALUE_EXT_URI_UPPER = '{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}';
const RICH_VALUE_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
const DYNAMIC_ARRAY_EXT_URI_UPPER = '{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}';
const DYNAMIC_ARRAY_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';

/**
 * 元数据类型声明（对应 `<metadataType>`，ECMA-376 Part 1 §18.9.10）。
 * @public
 */
export interface MetadataType {
    readonly name: string;
    readonly minSupportedVersion: number;
    readonly ghostRow: boolean | undefined;
    readonly ghostCol: boolean | undefined;
    readonly edit: boolean | undefined;
    readonly delete: boolean | undefined;
    readonly copy: boolean | undefined;
    readonly pasteAll: boolean | undefined;
    readonly pasteFormulas: boolean | undefined;
    readonly pasteValues: boolean | undefined;
    readonly pasteFormats: boolean | undefined;
    readonly pasteComments: boolean | undefined;
    readonly pasteDataValidation: boolean | undefined;
    readonly pasteBorders: boolean | undefined;
    readonly pasteColWidths: boolean | undefined;
    readonly pasteNumberFormats: boolean | undefined;
    readonly merge: boolean | undefined;
    readonly splitFirst: boolean | undefined;
    readonly splitAll: boolean | undefined;
    readonly rowColShift: boolean | undefined;
    readonly clearAll: boolean | undefined;
    readonly clearFormats: boolean | undefined;
    readonly clearContents: boolean | undefined;
    readonly clearComments: boolean | undefined;
    readonly assign: boolean | undefined;
    readonly coerce: boolean | undefined;
    readonly adjust: boolean | undefined;
    readonly cellMeta: boolean | undefined;
}

/**
 * 单个元数据记录（对应 `<rc>` / `CT_MetadataRecord`，ECMA-376 Part 1 §18.9.15）。
 * @public
 */
export interface MetadataRecord {
    /** 指向 `<metadataTypes>` 的 1-based 类型索引。 */
    readonly t: number;
    /** 零基索引。XLMDX 指向 mdxMetadata 记录，其他类型指向同名 futureMetadata 的块。 */
    readonly v: number;
}

/**
 * 单个单元格/值元数据块（对应 `<bk>` / `CT_MetadataBlock`，ECMA-376 Part 1 §18.9.1）。
 * @public
 */
export interface MetadataBlock {
    readonly rc: readonly MetadataRecord[];
}

/**
 * `[MS-XLSX]` 动态数组元数据扩展（`<xda:dynamicArrayProperties>`，URI `{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}`）。
 * @public
 */
export interface DynamicArrayPropertiesExtension {
    readonly type: 'dynamicArrayProperties';
    readonly uri: string;
    readonly fDynamic: boolean | undefined;
    readonly fCollapsed: boolean | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 富值块（[MS-XLSX] §2.6.176）。i 为富值部件中的零基索引，不解引用。
 * @public
 */
export interface RichValueBlockExtension {
    readonly type: 'rvb';
    readonly uri: string;
    readonly i: number;
}

/**
 * 未来元数据容器及其块上的扩展。未知扩展保留独立的 `XmlNode`。
 * @public
 */
export type FutureMetadataExtension =
    | DynamicArrayPropertiesExtension
    | RichValueBlockExtension
    | UnknownExtension;

/**
 * 单个扩展未来元数据块（对应 `<futureMetadata>/<bk>`，ECMA-376 Part 1 §18.9.2）。
 * @public
 */
export interface FutureMetadataBlock {
    readonly extLst: readonly FutureMetadataExtension[];
}

/**
 * 扩展未来元数据容器（对应 `<futureMetadata>`，ECMA-376 Part 1 §18.9.4）。
 * @public
 */
export interface FutureMetadata {
    readonly name: string;
    readonly count: number | undefined;
    readonly bk: readonly FutureMetadataBlock[];
    readonly extLst: readonly FutureMetadataExtension[];
}

/**
 * `xl/metadata.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.9.8 `<metadata>`）。
 * @public
 */
export interface MetadataPart extends XmlPartModel {
    readonly metadataTypes: readonly MetadataType[];
    readonly metadataStrings: readonly string[];
    readonly mdxMetadata: MdxMetadata | undefined;
    readonly futureMetadata: readonly FutureMetadata[];
    readonly cellMetadata: readonly MetadataBlock[];
    readonly valueMetadata: readonly MetadataBlock[];
    readonly extLst: readonly UnknownExtension[];
}

const METADATA_CHILD_ORDER = new Map<string, number>([
    ['metadataTypes', 0],
    ['metadataStrings', 1],
    ['mdxMetadata', 2],
    ['futureMetadata', 3],
    ['cellMetadata', 4],
    ['valueMetadata', 5],
    ['extLst', 6],
]);

/**
 * 通过 `XmlReader` 单遍流式解析 `xl/metadata.xml` 为忠实的 `MetadataPart`。
 */
export function parseMetadataPart(part: Part): MetadataPart {
    const bytes = part.bytes();
    const partPath = part.path;

    let metadataTypes: readonly MetadataType[] | undefined;
    let metadataStrings: readonly string[] | undefined;
    const futureMetadata: FutureMetadata[] = [];
    let cellMetadata: readonly MetadataBlock[] | undefined;
    let valueMetadata: readonly MetadataBlock[] | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let mdxMetadata: MdxMetadata | undefined;
    let sawExtLst = false;
    let lastOrder = -1;

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'metadata')) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Expected root element <metadata> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            if (
                (child.name === 'mdxMetadata' || child.name === 'futureMetadata') &&
                child.namespace !== root.namespace
            )
                return;
            const order = METADATA_CHILD_ORDER.get(child.name);
            if (order !== undefined) {
                if (order < lastOrder) {
                    throw new XlsxError(
                        'INVALID_METADATA',
                        `Invalid element order: <${child.name}> appears out of sequence in ${partPath}`,
                        { path: partPath },
                    );
                }
                lastOrder = order;
            }

            switch (child.name) {
                case 'metadataTypes':
                    if (metadataTypes !== undefined) {
                        throw new XlsxError(
                            'INVALID_METADATA',
                            `Duplicate <metadataTypes> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    metadataTypes = readMetadataTypes(r, child, partPath);
                    break;
                case 'metadataStrings':
                    if (metadataStrings !== undefined) {
                        throw new XlsxError(
                            'INVALID_METADATA',
                            `Duplicate <metadataStrings> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    metadataStrings = readMetadataStrings(r, child, partPath);
                    break;
                case 'mdxMetadata':
                    if (mdxMetadata) {
                        throw new XlsxError(
                            'INVALID_METADATA',
                            `Duplicate <mdxMetadata> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    mdxMetadata = readMdxMetadata(r, child, partPath);
                    break;
                case 'futureMetadata':
                    futureMetadata.push(readFutureMetadata(r, child, partPath));
                    break;
                case 'cellMetadata':
                    if (cellMetadata !== undefined) {
                        throw new XlsxError(
                            'INVALID_METADATA',
                            `Duplicate <cellMetadata> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    cellMetadata = readMetadataBlocks(r, child, 'cellMetadata', partPath);
                    break;
                case 'valueMetadata':
                    if (valueMetadata !== undefined) {
                        throw new XlsxError(
                            'INVALID_METADATA',
                            `Duplicate <valueMetadata> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    valueMetadata = readMetadataBlocks(r, child, 'valueMetadata', partPath);
                    break;
                case 'extLst':
                    if (sawExtLst) {
                        throw new XlsxError(
                            'INVALID_METADATA',
                            `Duplicate <extLst> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sawExtLst = true;
                    extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_METADATA', partPath);
                    break;
            }
        });
    });

    return {
        ...createXmlPartBase(part, bytes),
        metadataTypes: metadataTypes ?? [],
        metadataStrings: metadataStrings ?? [],
        mdxMetadata,
        futureMetadata,
        cellMetadata: cellMetadata ?? [],
        valueMetadata: valueMetadata ?? [],
        extLst,
    };
}

function readMetadataTypes(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
): readonly MetadataType[] {
    validateOptionalCount(tag.attr('count'), 'metadataTypes', partPath);
    const out: MetadataType[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'metadataType')) {
            return;
        }
        out.push(readMetadataType(child, partPath));
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_METADATA',
            `<metadataTypes> requires at least one <metadataType> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readMetadataType(tag: XmlStartTag, partPath: string): MetadataType {
    const rawName = tag.attr('name');
    if (rawName === undefined) {
        throw new XlsxError(
            'INVALID_METADATA',
            `Missing required name on <metadataType> in ${partPath}`,
            { path: partPath },
        );
    }
    const rawMinVer = tag.attr('minSupportedVersion');
    const minSupportedVersion = rawMinVer !== undefined ? parseUnsignedInt(rawMinVer) : undefined;
    if (minSupportedVersion === undefined) {
        throw new XlsxError(
            'INVALID_METADATA',
            `Invalid or missing minSupportedVersion ${JSON.stringify(rawMinVer)} on <metadataType> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        name: decodeXstring(rawName),
        minSupportedVersion,
        ghostRow: parseOptionalBool(tag.attr('ghostRow'), 'ghostRow', partPath),
        ghostCol: parseOptionalBool(tag.attr('ghostCol'), 'ghostCol', partPath),
        edit: parseOptionalBool(tag.attr('edit'), 'edit', partPath),
        delete: parseOptionalBool(tag.attr('delete'), 'delete', partPath),
        copy: parseOptionalBool(tag.attr('copy'), 'copy', partPath),
        pasteAll: parseOptionalBool(tag.attr('pasteAll'), 'pasteAll', partPath),
        pasteFormulas: parseOptionalBool(tag.attr('pasteFormulas'), 'pasteFormulas', partPath),
        pasteValues: parseOptionalBool(tag.attr('pasteValues'), 'pasteValues', partPath),
        pasteFormats: parseOptionalBool(tag.attr('pasteFormats'), 'pasteFormats', partPath),
        pasteComments: parseOptionalBool(tag.attr('pasteComments'), 'pasteComments', partPath),
        pasteDataValidation: parseOptionalBool(
            tag.attr('pasteDataValidation'),
            'pasteDataValidation',
            partPath,
        ),
        pasteBorders: parseOptionalBool(tag.attr('pasteBorders'), 'pasteBorders', partPath),
        pasteColWidths: parseOptionalBool(tag.attr('pasteColWidths'), 'pasteColWidths', partPath),
        pasteNumberFormats: parseOptionalBool(
            tag.attr('pasteNumberFormats'),
            'pasteNumberFormats',
            partPath,
        ),
        merge: parseOptionalBool(tag.attr('merge'), 'merge', partPath),
        splitFirst: parseOptionalBool(tag.attr('splitFirst'), 'splitFirst', partPath),
        splitAll: parseOptionalBool(tag.attr('splitAll'), 'splitAll', partPath),
        rowColShift: parseOptionalBool(tag.attr('rowColShift'), 'rowColShift', partPath),
        clearAll: parseOptionalBool(tag.attr('clearAll'), 'clearAll', partPath),
        clearFormats: parseOptionalBool(tag.attr('clearFormats'), 'clearFormats', partPath),
        clearContents: parseOptionalBool(tag.attr('clearContents'), 'clearContents', partPath),
        clearComments: parseOptionalBool(tag.attr('clearComments'), 'clearComments', partPath),
        assign: parseOptionalBool(tag.attr('assign'), 'assign', partPath),
        coerce: parseOptionalBool(tag.attr('coerce'), 'coerce', partPath),
        adjust: parseOptionalBool(tag.attr('adjust'), 'adjust', partPath),
        cellMeta: parseOptionalBool(tag.attr('cellMeta'), 'cellMeta', partPath),
    };
}

function readMetadataStrings(r: XmlReader, tag: XmlStartTag, partPath: string): readonly string[] {
    validateOptionalCount(tag.attr('count'), 'metadataStrings', partPath);
    const out: string[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 's')) {
            return;
        }
        const rawV = child.attr('v');
        if (rawV === undefined) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Missing required v attribute on <metadataStrings>/<s> in ${partPath}`,
                { path: partPath },
            );
        }
        out.push(decodeXstring(rawV));
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_METADATA',
            `<metadataStrings> requires at least one <s> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readFutureMetadata(r: XmlReader, tag: XmlStartTag, partPath: string): FutureMetadata {
    const rawName = tag.attr('name');
    if (rawName === undefined) {
        throw new XlsxError(
            'INVALID_METADATA',
            `Missing required name on <futureMetadata> in ${partPath}`,
            { path: partPath },
        );
    }
    const count = validateOptionalCount(tag.attr('count'), 'futureMetadata', partPath);

    const bk: FutureMetadataBlock[] = [];
    let extLst: readonly FutureMetadataExtension[] = [];
    let sawExtLst = false;

    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) {
            return;
        }
        if (child.name === 'bk') {
            if (sawExtLst) {
                throw new XlsxError(
                    'INVALID_METADATA',
                    `Invalid element order: <bk> must precede <extLst> in <futureMetadata> of ${partPath}`,
                    { path: partPath },
                );
            }
            bk.push(readFutureMetadataBlock(r, child, partPath));
        } else if (child.name === 'extLst') {
            if (sawExtLst) {
                throw new XlsxError(
                    'INVALID_METADATA',
                    `Duplicate <extLst> inside <futureMetadata> in ${partPath}`,
                    { path: partPath },
                );
            }
            sawExtLst = true;
            extLst = readFutureExtensions(r, partPath, tag.namespace);
        }
    });

    return {
        name: decodeXstring(rawName),
        count,
        bk,
        extLst,
    };
}

function readFutureMetadataBlock(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
): FutureMetadataBlock {
    let extLst: readonly FutureMetadataExtension[] = [];
    let sawExtLst = false;

    r.readChildren((child) => {
        if (child.namespace !== tag.namespace || child.name !== 'extLst') {
            return;
        }
        if (sawExtLst) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Duplicate <extLst> inside <futureMetadata>/<bk> in ${partPath}`,
                { path: partPath },
            );
        }
        sawExtLst = true;
        extLst = readFutureExtensions(r, partPath, tag.namespace);
    });
    return { extLst };
}

function readFutureExtensions(r: XmlReader, partPath: string, ns: string | undefined) {
    return readExtLst<DynamicArrayPropertiesExtension | RichValueBlockExtension>(
        r,
        (namespace) => namespace === ns,
        'INVALID_METADATA',
        partPath,
        (extReader, _tag, uri) => {
            if (uri === undefined) return undefined;
            switch (uri.toUpperCase()) {
                case DYNAMIC_ARRAY_EXT_URI_UPPER:
                    return readDynamicArrayPropertiesExtension(extReader, uri, partPath, ns);
                case RICH_VALUE_EXT_URI_UPPER:
                    return readExtensionChild<RichValueBlockExtension>(
                        extReader,
                        RICH_VALUE_NS,
                        'rvb',
                        partPath,
                        (child) => {
                            const i = requiredIndex(child, partPath, 'i');
                            if (extReader.readSimpleText() !== '')
                                throw new XlsxError(
                                    'INVALID_METADATA',
                                    `Expected empty <rvb> in ${partPath}`,
                                    { path: partPath },
                                );
                            return { type: 'rvb', uri, i };
                        },
                        'INVALID_METADATA',
                    );
                default:
                    return undefined;
            }
        },
    );
}

function readDynamicArrayPropertiesExtension(
    r: XmlReader,
    uri: string,
    partPath: string,
    ns: string | undefined,
): DynamicArrayPropertiesExtension {
    return readExtensionChild<DynamicArrayPropertiesExtension>(
        r,
        DYNAMIC_ARRAY_NS,
        'dynamicArrayProperties',
        partPath,
        (child) => {
            const fDynamic = parseOptionalBool(
                child.attr('fDynamic'),
                'fDynamic',
                partPath,
                child.name,
            );
            const fCollapsed = parseOptionalBool(
                child.attr('fCollapsed'),
                'fCollapsed',
                partPath,
                child.name,
            );
            let extLst: readonly UnknownExtension[] | undefined;
            r.readChildren((nested) => {
                if (nested.namespace !== DYNAMIC_ARRAY_NS) return;
                if (nested.name !== 'extLst' || extLst !== undefined)
                    throw new XlsxError(
                        'INVALID_METADATA',
                        `Unexpected <${nested.name}> in <dynamicArrayProperties> in ${partPath}`,
                        { path: partPath },
                    );
                extLst = readExtLst(
                    r,
                    (namespace) => namespace === ns,
                    'INVALID_METADATA',
                    partPath,
                );
            });
            return {
                type: 'dynamicArrayProperties',
                uri,
                fDynamic,
                fCollapsed,
                extLst: extLst ?? [],
            };
        },
        'INVALID_METADATA',
    );
}

function readMetadataBlocks(
    r: XmlReader,
    tag: XmlStartTag,
    containerName: 'cellMetadata' | 'valueMetadata',
    partPath: string,
): readonly MetadataBlock[] {
    validateOptionalCount(tag.attr('count'), containerName, partPath);
    const out: MetadataBlock[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'bk')) {
            return;
        }
        out.push(readMetadataBlock(r, containerName, partPath));
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_METADATA',
            `<${containerName}> requires at least one <bk> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readMetadataBlock(
    r: XmlReader,
    containerName: 'cellMetadata' | 'valueMetadata',
    partPath: string,
): MetadataBlock {
    const rc: MetadataRecord[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'rc')) {
            return;
        }
        const rawT = child.attr('t');
        const t = rawT !== undefined ? parsePositiveUnsignedInt(rawT) : undefined;
        if (t === undefined) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Invalid or missing 1-based t ${JSON.stringify(rawT)} on <${containerName}>/<bk>/<rc> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawV = child.attr('v');
        const v = rawV !== undefined ? parseUnsignedInt(rawV) : undefined;
        if (v === undefined) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Invalid or missing v ${JSON.stringify(rawV)} on <${containerName}>/<bk>/<rc> in ${partPath}`,
                { path: partPath },
            );
        }
        rc.push({ t, v });
    });
    if (rc.length === 0) {
        throw new XlsxError(
            'INVALID_METADATA',
            `<${containerName}>/<bk> requires at least one <rc> child in ${partPath}`,
            { path: partPath },
        );
    }
    return { rc };
}

function validateOptionalCount(
    raw: string | undefined,
    elemName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_METADATA',
            `Invalid count ${JSON.stringify(raw)} on <${elemName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
    element = 'metadataType',
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_METADATA',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${element}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
