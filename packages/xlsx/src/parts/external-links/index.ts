import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRef } from '../../common/cell-ref.js';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_STRICT_NS,
    isSpreadsheetNs,
} from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import type { CellType } from '../worksheet/sheet-data.js';

/**
 * 外部工作簿工作表名条目（`<sheetName>`，ECMA-376 Part 1 §18.14.15 `CT_ExternalSheetName`）。
 * @public
 */
export interface ExternalSheetName {
    readonly val: string | undefined;
}

/**
 * 外部工作簿命名定义（`<definedName>`，ECMA-376 Part 1 §18.14.6 `CT_ExternalDefinedName`）。
 * @public
 */
export interface ExternalDefinedName {
    readonly name: string;
    readonly refersTo: string | undefined;
    readonly sheetId: number | undefined;
}

/**
 * 外部工作簿缓存单元格（`<cell>`，ECMA-376 Part 1 §18.14.1 `CT_ExternalCell`）。
 * @public
 */
export interface ExternalCell {
    readonly r: string | undefined;
    readonly t: CellType | undefined;
    readonly vm: number | undefined;
    readonly v: string | undefined;
}

/**
 * 外部工作簿缓存行（`<row>`，ECMA-376 Part 1 §18.14.11 `CT_ExternalRow`）。
 * @public
 */
export interface ExternalRow {
    readonly r: number;
    readonly cells: readonly ExternalCell[];
}

/**
 * 外部工作簿单张工作表缓存数据（`<sheetData>`，ECMA-376 Part 1 §18.14.12 `CT_ExternalSheetData`）。
 * @public
 */
export interface ExternalSheetData {
    readonly sheetId: number;
    readonly refreshError: boolean | undefined;
    readonly rows: readonly ExternalRow[];
}

/**
 * 外部工作簿的替代绝对或相对 URL 关系引用（[MS-XLSX] §2.6.227 `CT_AlternateUrl`）。
 * @public
 */
export interface ExternalBookAlternateUrl {
    readonly rId: string;
}

/**
 * 外部工作簿的替代 URL 与服务标识（`<xxl21:alternateUrls>`，[MS-XLSX] §2.6.228）。
 * @public
 */
export interface ExternalBookAlternateUrls {
    readonly driveId: string | undefined;
    readonly itemId: string | undefined;
    readonly absoluteUrl: ExternalBookAlternateUrl | undefined;
    readonly relativeUrl: ExternalBookAlternateUrl | undefined;
}

/**
 * 外部工作簿链接定义（`<externalBook>`，ECMA-376 Part 1 §18.14.7 `CT_ExternalBook`）。
 * @public
 */
export interface ExternalBook {
    readonly rId: string;
    /** 省略时为 `undefined`，显式空元素保留各字段均为 `undefined` 的对象。 */
    readonly alternateUrls: ExternalBookAlternateUrls | undefined;
    readonly sheetNames: readonly ExternalSheetName[];
    readonly definedNames: readonly ExternalDefinedName[];
    readonly sheetDataSet: readonly ExternalSheetData[];
}

/**
 * DDE 缓存值类型（`ST_DdeValueType`，ECMA-376 Part 1 §18.18.21）。
 * @public
 */
export type DdeValueType = 'nil' | 'b' | 'n' | 'e' | 'str';

/**
 * DDE 单个缓存值（`<value>`，ECMA-376 Part 1 §18.14.17 `CT_DdeValue`）。
 * @public
 */
export interface DdeValue {
    readonly t: DdeValueType | undefined;
    readonly val: string;
}

/**
 * DDE 缓存值矩阵（`<values>`，ECMA-376 Part 1 §18.14.18 `CT_DdeValues`）。
 * @public
 */
export interface DdeValues {
    readonly rows: number | undefined;
    readonly cols: number | undefined;
    readonly values: readonly DdeValue[];
}

/**
 * DDE 链接项（`<ddeItem>`，ECMA-376 Part 1 §18.14.3 `CT_DdeItem`）。
 * @public
 */
export interface DdeItem {
    readonly name: string | undefined;
    readonly ole: boolean | undefined;
    readonly advise: boolean | undefined;
    readonly preferPic: boolean | undefined;
    readonly values: DdeValues | undefined;
}

/**
 * DDE 外部链接（`<ddeLink>`，ECMA-376 Part 1 §18.14.5 `CT_DdeLink`）。
 * @public
 */
export interface DdeLink {
    readonly ddeService: string;
    readonly ddeTopic: string;
    readonly ddeItems: readonly DdeItem[];
}

/**
 * OLE 链接项（`<oleItem>`，ECMA-376 Part 1 §18.14.9 `CT_OleItem`）。
 * @public
 */
export interface OleItem {
    readonly name: string;
    readonly icon: boolean | undefined;
    readonly advise: boolean | undefined;
    readonly preferPic: boolean | undefined;
}

/**
 * OLE 外部链接（`<oleLink>`，ECMA-376 Part 1 §18.14.10 `CT_OleLink`）。
 * @public
 */
export interface OleLink {
    readonly rId: string;
    readonly progId: string;
    readonly oleItems: readonly OleItem[];
}

/**
 * 外部链接 Part（`xl/externalLinks/externalLink*.xml`，ECMA-376 Part 1 §18.14.8 `CT_ExternalLink`）的 1:1 忠实只读模型。
 * @public
 */
export interface ExternalLinkPart extends XmlPartModel {
    readonly externalBook: ExternalBook | undefined;
    readonly ddeLink: DdeLink | undefined;
    readonly oleLink: OleLink | undefined;
    readonly extLst: readonly UnknownExtension[];
}

const XXL21 = 'http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021';
const VALID_CELL_TYPES = new Set<string>(['b', 'd', 'e', 'inlineStr', 'n', 's', 'str']);
const VALID_DDE_VALUE_TYPES = new Set<string>(['nil', 'b', 'n', 'e', 'str']);
const XML_UINT_PATTERN = /^\+?\d+$/;
const MAX_UINT = 0xffffffff;

/**
 * 流式解析 `xl/externalLinks/externalLink*.xml` 为忠实的 {@link ExternalLinkPart}。
 */
export function parseExternalLinkPart(part: Part): ExternalLinkPart {
    const bytes = part.bytes();
    const partPath = part.path;

    let externalBook: ExternalBook | undefined;
    let ddeLink: DdeLink | undefined;
    let oleLink: OleLink | undefined;
    let extLst: readonly UnknownExtension[] = [];

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (
                root.name !== 'externalLink' ||
                root.namespace === undefined ||
                !isSpreadsheetNs(root.namespace)
            ) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Expected root element <externalLink> in SpreadsheetML namespace in ${partPath}`,
                    { path: partPath },
                );
            }
            const rootNs = root.namespace;
            const relNs = rootNs === SPREADSHEET_STRICT_NS ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;

            let sawPayload = false;
            let sawExtLst = false;

            r.readChildren((child) => {
                if (child.namespace !== rootNs) {
                    return;
                }
                switch (child.name) {
                    case 'externalBook':
                        if (sawPayload || sawExtLst) {
                            throw new XlsxError(
                                'INVALID_EXTERNAL_LINK',
                                `Unexpected or duplicate <externalBook> in ${partPath}`,
                                { path: partPath },
                            );
                        }
                        sawPayload = true;
                        externalBook = readExternalBook(r, child, rootNs, relNs, partPath);
                        return;
                    case 'ddeLink':
                        if (sawPayload || sawExtLst) {
                            throw new XlsxError(
                                'INVALID_EXTERNAL_LINK',
                                `Unexpected or duplicate <ddeLink> in ${partPath}`,
                                { path: partPath },
                            );
                        }
                        sawPayload = true;
                        ddeLink = readDdeLink(r, child, rootNs, partPath);
                        return;
                    case 'oleLink':
                        if (sawPayload || sawExtLst) {
                            throw new XlsxError(
                                'INVALID_EXTERNAL_LINK',
                                `Unexpected or duplicate <oleLink> in ${partPath}`,
                                { path: partPath },
                            );
                        }
                        sawPayload = true;
                        oleLink = readOleLink(r, child, rootNs, relNs, partPath);
                        return;
                    case 'extLst':
                        if (sawExtLst) {
                            throw new XlsxError(
                                'INVALID_EXTERNAL_LINK',
                                `Duplicate <extLst> in ${partPath}`,
                                { path: partPath },
                            );
                        }
                        sawExtLst = true;
                        extLst = readExtLst(
                            r,
                            (ns) => ns === rootNs,
                            'INVALID_EXTERNAL_LINK',
                            partPath,
                        );
                        return;
                    default:
                        throw new XlsxError(
                            'INVALID_EXTERNAL_LINK',
                            `Unexpected element <${child.name}> in <externalLink> in ${partPath}`,
                            { path: partPath },
                        );
                }
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Invalid externalLink XML: ${err.message}`,
                { path: partPath, cause: err },
            );
        }
        throw err;
    }

    return {
        ...createXmlPartBase(part, bytes),
        externalBook,
        ddeLink,
        oleLink,
        extLst,
    };
}

function readExternalBook(
    r: XmlReader,
    tag: XmlStartTag,
    rootNs: string,
    relNs: string,
    partPath: string,
): ExternalBook {
    const rId = readRequiredRelId(tag, relNs, '<externalBook>', partPath);
    let alternateUrls: ExternalBookAlternateUrls | undefined;
    let sheetNames: readonly ExternalSheetName[] = [];
    let definedNames: readonly ExternalDefinedName[] = [];
    let sheetDataSet: readonly ExternalSheetData[] = [];

    // 仅跟踪主命名空间内 sheetNames、definedNames、sheetDataSet 的顺序。
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace === XXL21) {
            if (child.name !== 'alternateUrls' || alternateUrls !== undefined) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Unexpected or duplicate <xxl21:${child.name}> in <externalBook> in ${partPath}`,
                    { path: partPath },
                );
            }
            alternateUrls = readAlternateUrls(r, child, partPath);
            return;
        }
        if (child.namespace !== rootNs) {
            return;
        }
        switch (child.name) {
            case 'sheetNames':
                if (stage >= 1) {
                    throw new XlsxError(
                        'INVALID_EXTERNAL_LINK',
                        `Unexpected or duplicate <sheetNames> in <externalBook> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                sheetNames = readExternalSheetNames(r, rootNs, partPath);
                return;
            case 'definedNames':
                if (stage >= 2) {
                    throw new XlsxError(
                        'INVALID_EXTERNAL_LINK',
                        `Unexpected or duplicate <definedNames> in <externalBook> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                definedNames = readExternalDefinedNames(r, rootNs, partPath);
                return;
            case 'sheetDataSet':
                if (stage >= 3) {
                    throw new XlsxError(
                        'INVALID_EXTERNAL_LINK',
                        `Unexpected or duplicate <sheetDataSet> in <externalBook> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                sheetDataSet = readExternalSheetDataSet(r, rootNs, partPath);
                return;
            default:
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Unexpected element <${child.name}> in <externalBook> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    return { rId, alternateUrls, sheetNames, definedNames, sheetDataSet };
}

function readAlternateUrls(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
): ExternalBookAlternateUrls {
    const driveId = tag.attr('driveId');
    const itemId = tag.attr('itemId');
    let absoluteUrl: ExternalBookAlternateUrl | undefined;
    let relativeUrl: ExternalBookAlternateUrl | undefined;

    function readUrl(child: XmlStartTag): ExternalBookAlternateUrl {
        // [MS-XLSX] §5.34 固定导入 Transitional 关系命名空间，与主元素的命名空间无关。
        const context = `<xxl21:${child.name}>`;
        const rId = readRequiredRelId(child, OFFICE_REL_NS, context, partPath);
        if (r.readSimpleText() !== '') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Expected empty ${context} in ${partPath}`,
                {
                    path: partPath,
                },
            );
        }
        return { rId };
    }

    r.readChildren((child) => {
        if (child.namespace === XXL21 && relativeUrl === undefined) {
            if (child.name === 'absoluteUrl' && absoluteUrl === undefined) {
                absoluteUrl = readUrl(child);
                return;
            }
            if (child.name === 'relativeUrl') {
                relativeUrl = readUrl(child);
                return;
            }
        }
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Unexpected or duplicate <${child.name}> in <xxl21:alternateUrls> in ${partPath}`,
            { path: partPath },
        );
    });
    return { driveId, itemId, absoluteUrl, relativeUrl };
}

function readExternalSheetNames(
    r: XmlReader,
    rootNs: string,
    partPath: string,
): readonly ExternalSheetName[] {
    const out: ExternalSheetName[] = [];
    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'sheetName') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${child.name}> in <sheetNames> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawVal = child.attr('val');
        out.push({ val: rawVal !== undefined ? decodeXstring(rawVal) : undefined });
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `<sheetNames> requires at least one <sheetName> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readExternalDefinedNames(
    r: XmlReader,
    rootNs: string,
    partPath: string,
): readonly ExternalDefinedName[] {
    const out: ExternalDefinedName[] = [];
    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'definedName') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${child.name}> in <definedNames> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawName = child.attr('name');
        if (rawName === undefined) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Missing required name attribute on <definedName> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawRefersTo = child.attr('refersTo');
        const sheetId = parseOptionalUint(child.attr('sheetId'), '<definedName sheetId>', partPath);
        out.push({
            name: decodeXstring(rawName),
            refersTo: rawRefersTo !== undefined ? decodeXstring(rawRefersTo) : undefined,
            sheetId,
        });
    });
    return out;
}

function readExternalSheetDataSet(
    r: XmlReader,
    rootNs: string,
    partPath: string,
): readonly ExternalSheetData[] {
    const out: ExternalSheetData[] = [];
    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'sheetData') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${child.name}> in <sheetDataSet> in ${partPath}`,
                { path: partPath },
            );
        }
        const sheetId = parseRequiredUint(child.attr('sheetId'), '<sheetData sheetId>', partPath);
        const refreshError = parseOptionalBool(
            child.attr('refreshError'),
            '<sheetData refreshError>',
            partPath,
        );
        const rows: ExternalRow[] = [];
        r.readChildren((rowTag) => {
            if (rowTag.namespace !== rootNs) {
                return;
            }
            if (rowTag.name !== 'row') {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Unexpected element <${rowTag.name}> in <sheetData> in ${partPath}`,
                    { path: partPath },
                );
            }
            rows.push(readExternalRow(r, rowTag, rootNs, partPath));
        });
        out.push({ sheetId, refreshError, rows });
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `<sheetDataSet> requires at least one <sheetData> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readExternalRow(
    r: XmlReader,
    tag: XmlStartTag,
    rootNs: string,
    partPath: string,
): ExternalRow {
    const rowNum = parseRequiredUint(tag.attr('r'), '<row r>', partPath);
    if (rowNum === 0) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Invalid row number 0 on <row r> in ${partPath}`,
            { path: partPath },
        );
    }
    const cells: ExternalCell[] = [];
    r.readChildren((cellTag) => {
        if (cellTag.namespace !== rootNs) {
            return;
        }
        if (cellTag.name !== 'cell') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${cellTag.name}> in <row> in ${partPath}`,
                { path: partPath },
            );
        }
        cells.push(readExternalCell(r, cellTag, rootNs, partPath));
    });
    return { r: rowNum, cells };
}

function readExternalCell(
    r: XmlReader,
    tag: XmlStartTag,
    rootNs: string,
    partPath: string,
): ExternalCell {
    const rawR = tag.attr('r');
    let cellRef: string | undefined;
    if (rawR !== undefined) {
        const trimmed = trimXmlWs(rawR);
        if (parseCellRef(trimmed) === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid cell ref ${JSON.stringify(rawR)} on <cell r> in ${partPath}`,
                { path: partPath, cellRef: rawR },
            );
        }
        cellRef = trimmed.toUpperCase();
    }

    const rawT = tag.attr('t');
    let t: CellType | undefined;
    if (rawT !== undefined) {
        if (!VALID_CELL_TYPES.has(rawT)) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Invalid cell type ${JSON.stringify(rawT)} on <cell t> in ${partPath}`,
                { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
            );
        }
        t = rawT as CellType;
    }

    const vm = parseOptionalUint(tag.attr('vm'), '<cell vm>', partPath);

    let v: string | undefined;
    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'v') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${child.name}> in <cell> in ${partPath}`,
                { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
            );
        }
        if (v !== undefined) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Duplicate <v> element in <cell> in ${partPath}`,
                { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
            );
        }
        v = decodeXstring(r.readText());
    });

    return { r: cellRef, t, vm, v };
}

function readDdeLink(r: XmlReader, tag: XmlStartTag, rootNs: string, partPath: string): DdeLink {
    const rawService = tag.attr('ddeService');
    const rawTopic = tag.attr('ddeTopic');
    if (rawService === undefined || rawTopic === undefined) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Missing required ddeService/ddeTopic attribute on <ddeLink> in ${partPath}`,
            { path: partPath },
        );
    }

    let ddeItems: readonly DdeItem[] = [];
    let sawItems = false;

    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'ddeItems' || sawItems) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected or duplicate <${child.name}> in <ddeLink> in ${partPath}`,
                { path: partPath },
            );
        }
        sawItems = true;
        ddeItems = readDdeItems(r, rootNs, partPath);
    });

    return {
        ddeService: decodeXstring(rawService),
        ddeTopic: decodeXstring(rawTopic),
        ddeItems,
    };
}

function readDdeItems(r: XmlReader, rootNs: string, partPath: string): readonly DdeItem[] {
    const out: DdeItem[] = [];
    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'ddeItem') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${child.name}> in <ddeItems> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawName = child.attr('name');
        const ole = parseOptionalBool(child.attr('ole'), '<ddeItem ole>', partPath);
        const advise = parseOptionalBool(child.attr('advise'), '<ddeItem advise>', partPath);
        const preferPic = parseOptionalBool(
            child.attr('preferPic'),
            '<ddeItem preferPic>',
            partPath,
        );

        let values: DdeValues | undefined;
        r.readChildren((valTag) => {
            if (valTag.namespace !== rootNs) {
                return;
            }
            if (valTag.name !== 'values' || values !== undefined) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Unexpected or duplicate <${valTag.name}> in <ddeItem> in ${partPath}`,
                    { path: partPath },
                );
            }
            values = readDdeValues(r, valTag, rootNs, partPath);
        });

        out.push({
            name: rawName !== undefined ? decodeXstring(rawName) : undefined,
            ole,
            advise,
            preferPic,
            values,
        });
    });
    return out;
}

function readDdeValues(
    r: XmlReader,
    tag: XmlStartTag,
    rootNs: string,
    partPath: string,
): DdeValues {
    const rows = parseOptionalUint(tag.attr('rows'), '<values rows>', partPath);
    const cols = parseOptionalUint(tag.attr('cols'), '<values cols>', partPath);
    const values: DdeValue[] = [];

    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'value') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${child.name}> in <values> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawT = child.attr('t');
        let t: DdeValueType | undefined;
        if (rawT !== undefined) {
            if (!VALID_DDE_VALUE_TYPES.has(rawT)) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Invalid DDE value type ${JSON.stringify(rawT)} on <value t> in ${partPath}`,
                    { path: partPath },
                );
            }
            t = rawT as DdeValueType;
        }

        let val: string | undefined;
        r.readChildren((valChild) => {
            if (valChild.namespace !== rootNs) {
                return;
            }
            if (valChild.name !== 'val' || val !== undefined) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Unexpected or duplicate <${valChild.name}> in <value> in ${partPath}`,
                    { path: partPath },
                );
            }
            val = decodeXstring(r.readText());
        });
        if (val === undefined) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `<value> requires a <val> child element in ${partPath}`,
                { path: partPath },
            );
        }
        values.push({ t, val });
    });

    if (values.length === 0) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `<values> requires at least one <value> child in ${partPath}`,
            { path: partPath },
        );
    }

    return { rows, cols, values };
}

function readOleLink(
    r: XmlReader,
    tag: XmlStartTag,
    rootNs: string,
    relNs: string,
    partPath: string,
): OleLink {
    const rId = readRequiredRelId(tag, relNs, '<oleLink>', partPath);
    const rawProgId = tag.attr('progId');
    if (rawProgId === undefined) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Missing required progId attribute on <oleLink> in ${partPath}`,
            { path: partPath },
        );
    }

    let oleItems: readonly OleItem[] = [];
    let sawItems = false;

    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'oleItems' || sawItems) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected or duplicate <${child.name}> in <oleLink> in ${partPath}`,
                { path: partPath },
            );
        }
        sawItems = true;
        oleItems = readOleItems(r, rootNs, partPath);
    });

    return { rId, progId: decodeXstring(rawProgId), oleItems };
}

function readOleItems(r: XmlReader, rootNs: string, partPath: string): readonly OleItem[] {
    const out: OleItem[] = [];
    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'oleItem') {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Unexpected element <${child.name}> in <oleItems> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawName = child.attr('name');
        if (rawName === undefined) {
            throw new XlsxError(
                'INVALID_EXTERNAL_LINK',
                `Missing required name attribute on <oleItem> in ${partPath}`,
                { path: partPath },
            );
        }
        out.push({
            name: decodeXstring(rawName),
            icon: parseOptionalBool(child.attr('icon'), '<oleItem icon>', partPath),
            advise: parseOptionalBool(child.attr('advise'), '<oleItem advise>', partPath),
            preferPic: parseOptionalBool(child.attr('preferPic'), '<oleItem preferPic>', partPath),
        });
    });
    return out;
}

function readRequiredRelId(
    tag: XmlStartTag,
    relNs: string,
    context: string,
    partPath: string,
): string {
    const raw = tag.attr('id', relNs);
    if (raw === undefined || trimXmlWs(raw).length === 0) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Missing required r:id attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return raw;
}

function trimXmlWs(raw: string): string {
    return raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

function parseRequiredUint(raw: string | undefined, context: string, partPath: string): number {
    if (raw === undefined) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Missing required attribute ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const parsed = parseOptionalUint(raw, context, partPath);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Invalid unsigned integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalUint(
    raw: string | undefined,
    context: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const trimmed = trimXmlWs(raw);
    if (!XML_UINT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Invalid unsigned integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > MAX_UINT) {
        throw new XlsxError(
            'INVALID_EXTERNAL_LINK',
            `Unsigned integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

function parseOptionalBool(
    raw: string | undefined,
    context: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const trimmed = trimXmlWs(raw);
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    throw new XlsxError(
        'INVALID_EXTERNAL_LINK',
        `Invalid boolean ${JSON.stringify(raw)} on ${context} in ${partPath}`,
        { path: partPath },
    );
}
