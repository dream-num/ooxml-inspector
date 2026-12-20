import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parsePositiveUnsignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst, readWithExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import { readAutoFilter, readSortState } from '../worksheet/auto-filter.js';
import type { AutoFilter, SortState } from '../worksheet/auto-filter.js';

/**
 * 表格数据源类型枚举（`ST_TableType`，ECMA-376 Part 1 §18.18.78）。
 * @public
 */
export type TableType = 'worksheet' | 'xml' | 'queryTable';

/**
 * 表格汇总行聚合函数枚举（`ST_TotalsRowFunction`，ECMA-376 Part 1 §18.18.83）。
 * @public
 */
export type TotalsRowFunction =
    | 'none'
    | 'sum'
    | 'min'
    | 'max'
    | 'average'
    | 'count'
    | 'countNums'
    | 'stdDev'
    | 'var'
    | 'custom';

/**
 * 表格列公式定义（对应 `CT_TableFormula`，ECMA-376 Part 1 §18.5.1.1 / §18.5.1.6）。
 * @public
 */
export interface TableFormula {
    readonly array: boolean | undefined;
    readonly text: string;
}

/**
 * 表格列 XML 映射属性（对应 `<xmlColumnPr>`，ECMA-376 Part 1 §18.5.1.7）。
 * @public
 */
export interface XmlColumnPr {
    readonly mapId: number;
    readonly xpath: string;
    readonly denormalized: boolean | undefined;
    readonly xmlDataType: string;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 表格列定义（对应 `<tableColumn>`，ECMA-376 Part 1 §18.5.1.3）。
 * @public
 */
export interface TableColumn {
    readonly id: number;
    /** `xr3:uid`，省略时为 `undefined`。 */
    readonly uid: string | undefined;
    readonly uniqueName: string | undefined;
    readonly name: string;
    readonly totalsRowFunction: TotalsRowFunction | undefined;
    readonly totalsRowLabel: string | undefined;
    readonly queryTableFieldId: number | undefined;
    readonly headerRowDxfId: number | undefined;
    readonly dataDxfId: number | undefined;
    readonly totalsRowDxfId: number | undefined;
    readonly headerRowCellStyle: string | undefined;
    readonly dataCellStyle: string | undefined;
    readonly totalsRowCellStyle: string | undefined;
    readonly calculatedColumnFormula: TableFormula | undefined;
    readonly totalsRowFormula: TableFormula | undefined;
    readonly xmlColumnPr: XmlColumnPr | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 表格样式应用信息（对应 `<tableStyleInfo>`，ECMA-376 Part 1 §18.5.1.5）。
 * @public
 */
export interface TableStyleInfo {
    readonly name: string | undefined;
    readonly showFirstColumn: boolean | undefined;
    readonly showLastColumn: boolean | undefined;
    readonly showRowStripes: boolean | undefined;
    readonly showColumnStripes: boolean | undefined;
}

/**
 * `xl/tables/table*.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.5.1.2 `<table>`）。
 * @public
 */
export interface TablePart extends XmlPartModel {
    readonly id: number;
    /** `xr:uid`，省略时为 `undefined`。 */
    readonly uid: string | undefined;
    readonly name: string | undefined;
    readonly displayName: string;
    readonly comment: string | undefined;
    readonly ref: string;
    readonly tableType: TableType | undefined;
    readonly headerRowCount: number | undefined;
    readonly insertRow: boolean | undefined;
    readonly insertRowShift: boolean | undefined;
    readonly totalsRowCount: number | undefined;
    readonly totalsRowShown: boolean | undefined;
    readonly published: boolean | undefined;
    readonly headerRowDxfId: number | undefined;
    readonly dataDxfId: number | undefined;
    readonly totalsRowDxfId: number | undefined;
    readonly headerRowBorderDxfId: number | undefined;
    readonly tableBorderDxfId: number | undefined;
    readonly totalsRowBorderDxfId: number | undefined;
    readonly headerRowCellStyle: string | undefined;
    readonly dataCellStyle: string | undefined;
    readonly totalsRowCellStyle: string | undefined;
    readonly connectionId: number | undefined;
    readonly autoFilter: AutoFilter | undefined;
    readonly sortState: SortState | undefined;
    readonly tableColumns: readonly TableColumn[];
    readonly tableStyleInfo: TableStyleInfo | undefined;
    readonly extLst: readonly UnknownExtension[];
}

const TABLE_TYPES = new Set<string>(['worksheet', 'xml', 'queryTable']);
const TOTALS_ROW_FUNCTIONS = new Set<string>([
    'none',
    'sum',
    'min',
    'max',
    'average',
    'count',
    'countNums',
    'stdDev',
    'var',
    'custom',
]);
const TABLE_CHILD_ORDER = new Map<string, number>([
    ['autoFilter', 0],
    ['sortState', 1],
    ['tableColumns', 2],
    ['tableStyleInfo', 3],
    ['extLst', 4],
]);
const TABLE_COL_CHILD_ORDER = new Map<string, number>([
    ['calculatedColumnFormula', 0],
    ['totalsRowFormula', 1],
    ['xmlColumnPr', 2],
    ['extLst', 3],
]);

/**
 * 通过 `XmlReader` 单遍流式解析表格 Part 为忠实的 `TablePart`。
 */
export function parseTablePart(part: Part): TablePart {
    const bytes = part.bytes();
    const partPath = part.path;
    const ctx = new PartParseContext(partPath);

    let id = 0;
    let uid: string | undefined;
    let name: string | undefined;
    let displayName = '';
    let comment: string | undefined;
    let ref = '';
    let tableType: TableType | undefined;
    let headerRowCount: number | undefined;
    let insertRow: boolean | undefined;
    let insertRowShift: boolean | undefined;
    let totalsRowCount: number | undefined;
    let totalsRowShown: boolean | undefined;
    let published: boolean | undefined;
    let headerRowDxfId: number | undefined;
    let dataDxfId: number | undefined;
    let totalsRowDxfId: number | undefined;
    let headerRowBorderDxfId: number | undefined;
    let tableBorderDxfId: number | undefined;
    let totalsRowBorderDxfId: number | undefined;
    let headerRowCellStyle: string | undefined;
    let dataCellStyle: string | undefined;
    let totalsRowCellStyle: string | undefined;
    let connectionId: number | undefined;
    let autoFilter: AutoFilter | undefined;
    let sortState: SortState | undefined;
    let tableColumns: readonly TableColumn[] | undefined;
    let tableStyleInfo: TableStyleInfo | undefined;
    let extLst: readonly UnknownExtension[] = [];

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'table')) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Expected root element <table> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        uid = readRevisionUid(root, partPath, 'INVALID_TABLE');
        const rawId = root.attr('id');
        const parsedId = rawId !== undefined ? parsePositiveUnsignedInt(rawId) : undefined;
        if (parsedId === undefined) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Invalid or missing positive id ${JSON.stringify(rawId)} on <table> in ${partPath}`,
                { path: partPath },
            );
        }
        id = parsedId;

        const rawDisplayName = root.attr('displayName');
        if (rawDisplayName === undefined) {
            throw new XlsxError('INVALID_TABLE', `Missing displayName on <table> in ${partPath}`, {
                path: partPath,
            });
        }
        displayName = decodeXstring(rawDisplayName);
        if (displayName.length === 0 || /\s/.test(displayName)) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Invalid displayName ${JSON.stringify(displayName)} on <table> in ${partPath}`,
                { path: partPath },
            );
        }

        const rawRef = root.attr('ref');
        if (rawRef === undefined) {
            throw new XlsxError('INVALID_TABLE', `Missing ref on <table> in ${partPath}`, {
                path: partPath,
            });
        }
        const range = parseCellRange(rawRef);
        if (range === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid ref ${JSON.stringify(rawRef)} on <table> in ${partPath}`,
                { path: partPath, cellRef: rawRef },
            );
        }
        ref = range.ref;

        name = decodeOptionalXstring(root.attr('name'));
        comment = decodeOptionalXstring(root.attr('comment'));
        tableType = parseOptionalEnum<TableType>(
            root.attr('tableType'),
            TABLE_TYPES,
            'table',
            'tableType',
            partPath,
        );
        headerRowCount = parseOptionalUint(
            root.attr('headerRowCount'),
            'table',
            'headerRowCount',
            partPath,
        );
        insertRow = parseOptionalBool(root.attr('insertRow'), 'table', 'insertRow', partPath);
        insertRowShift = parseOptionalBool(
            root.attr('insertRowShift'),
            'table',
            'insertRowShift',
            partPath,
        );
        totalsRowCount = parseOptionalUint(
            root.attr('totalsRowCount'),
            'table',
            'totalsRowCount',
            partPath,
        );
        totalsRowShown = parseOptionalBool(
            root.attr('totalsRowShown'),
            'table',
            'totalsRowShown',
            partPath,
        );
        published = parseOptionalBool(root.attr('published'), 'table', 'published', partPath);
        headerRowDxfId = parseOptionalUint(
            root.attr('headerRowDxfId'),
            'table',
            'headerRowDxfId',
            partPath,
        );
        dataDxfId = parseOptionalUint(root.attr('dataDxfId'), 'table', 'dataDxfId', partPath);
        totalsRowDxfId = parseOptionalUint(
            root.attr('totalsRowDxfId'),
            'table',
            'totalsRowDxfId',
            partPath,
        );
        headerRowBorderDxfId = parseOptionalUint(
            root.attr('headerRowBorderDxfId'),
            'table',
            'headerRowBorderDxfId',
            partPath,
        );
        tableBorderDxfId = parseOptionalUint(
            root.attr('tableBorderDxfId'),
            'table',
            'tableBorderDxfId',
            partPath,
        );
        totalsRowBorderDxfId = parseOptionalUint(
            root.attr('totalsRowBorderDxfId'),
            'table',
            'totalsRowBorderDxfId',
            partPath,
        );
        headerRowCellStyle = decodeOptionalXstring(root.attr('headerRowCellStyle'));
        dataCellStyle = decodeOptionalXstring(root.attr('dataCellStyle'));
        totalsRowCellStyle = decodeOptionalXstring(root.attr('totalsRowCellStyle'));
        connectionId = parseOptionalUint(
            root.attr('connectionId'),
            'table',
            'connectionId',
            partPath,
        );

        let lastOrder = -1;
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            const order = TABLE_CHILD_ORDER.get(child.name);
            if (order !== undefined) {
                if (order === lastOrder) {
                    throw new XlsxError(
                        'INVALID_TABLE',
                        `Duplicate <${child.name}> inside <table> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (order < lastOrder) {
                    throw new XlsxError(
                        'INVALID_TABLE',
                        `Invalid element order for <${child.name}> inside <table> in ${partPath}`,
                        { path: partPath },
                    );
                }
                lastOrder = order;
            }

            switch (child.name) {
                case 'autoFilter':
                    autoFilter = readAutoFilter(r, child, partPath, 'INVALID_TABLE', ctx);
                    break;
                case 'sortState':
                    sortState = readSortState(r, child, partPath, 'INVALID_TABLE', ctx);
                    break;
                case 'tableColumns':
                    tableColumns = readTableColumns(r, child, partPath);
                    break;
                case 'tableStyleInfo':
                    tableStyleInfo = readTableStyleInfo(child, partPath);
                    break;
                case 'extLst':
                    extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_TABLE', partPath);
                    break;
            }
        });
    });

    if (tableColumns === undefined) {
        throw new XlsxError('INVALID_TABLE', `Missing required <tableColumns> in ${partPath}`, {
            path: partPath,
        });
    }

    return {
        ...createXmlPartBase(part, bytes, ctx.diagnostics()),
        id,
        uid,
        name,
        displayName,
        comment,
        ref,
        tableType,
        headerRowCount,
        insertRow,
        insertRowShift,
        totalsRowCount,
        totalsRowShown,
        published,
        headerRowDxfId,
        dataDxfId,
        totalsRowDxfId,
        headerRowBorderDxfId,
        tableBorderDxfId,
        totalsRowBorderDxfId,
        headerRowCellStyle,
        dataCellStyle,
        totalsRowCellStyle,
        connectionId,
        autoFilter,
        sortState,
        tableColumns,
        tableStyleInfo,
        extLst,
    };
}

function readTableColumns(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
): readonly TableColumn[] {
    const rawCount = tag.attr('count');
    if (rawCount !== undefined && parseUnsignedInt(rawCount) === undefined) {
        throw new XlsxError(
            'INVALID_TABLE',
            `Invalid count ${JSON.stringify(rawCount)} on <tableColumns> in ${partPath}`,
            { path: partPath },
        );
    }

    const columns: TableColumn[] = [];
    const seenIds = new Set<number>();
    const seenNames = new Set<string>();
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'tableColumn')) {
            return;
        }
        const col = readTableColumn(r, child, partPath);
        if (seenIds.has(col.id)) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Duplicate <tableColumn> id ${col.id} in ${partPath}`,
                { path: partPath },
            );
        }
        seenIds.add(col.id);
        if (seenNames.has(col.name)) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Duplicate <tableColumn> name ${JSON.stringify(col.name)} in ${partPath}`,
                { path: partPath },
            );
        }
        seenNames.add(col.name);
        columns.push(col);
    });

    if (columns.length === 0) {
        throw new XlsxError(
            'INVALID_TABLE',
            `<tableColumns> requires at least one <tableColumn> child in ${partPath}`,
            { path: partPath },
        );
    }
    return columns;
}

function readTableColumn(r: XmlReader, tag: XmlStartTag, partPath: string): TableColumn {
    const uid = readRevisionUid(tag, partPath, 'INVALID_TABLE');
    const rawId = tag.attr('id');
    const id = rawId !== undefined ? parseUnsignedInt(rawId) : undefined;
    if (id === undefined) {
        throw new XlsxError(
            'INVALID_TABLE',
            `Invalid or missing id ${JSON.stringify(rawId)} on <tableColumn> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawName = tag.attr('name');
    if (rawName === undefined) {
        throw new XlsxError('INVALID_TABLE', `Missing name on <tableColumn> in ${partPath}`, {
            path: partPath,
        });
    }

    let calculatedColumnFormula: TableFormula | undefined;
    let totalsRowFormula: TableFormula | undefined;
    let xmlColumnPr: XmlColumnPr | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let lastOrder = -1;

    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) {
            return;
        }
        const order = TABLE_COL_CHILD_ORDER.get(child.name);
        if (order !== undefined) {
            if (order === lastOrder) {
                throw new XlsxError(
                    'INVALID_TABLE',
                    `Duplicate <${child.name}> inside <tableColumn> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (order < lastOrder) {
                throw new XlsxError(
                    'INVALID_TABLE',
                    `Invalid element order for <${child.name}> inside <tableColumn> in ${partPath}`,
                    { path: partPath },
                );
            }
            lastOrder = order;
        }

        if (child.name === 'calculatedColumnFormula') {
            calculatedColumnFormula = readTableFormula(r, child, partPath);
        } else if (child.name === 'totalsRowFormula') {
            totalsRowFormula = readTableFormula(r, child, partPath);
        } else if (child.name === 'xmlColumnPr') {
            xmlColumnPr = readXmlColumnPr(r, child, partPath);
        } else if (child.name === 'extLst') {
            extLst = readExtLst(r, (ns) => ns === tag.namespace, 'INVALID_TABLE', partPath);
        }
    });

    return {
        id,
        uid,
        uniqueName: decodeOptionalXstring(tag.attr('uniqueName')),
        name: decodeXstring(rawName),
        totalsRowFunction: parseOptionalEnum<TotalsRowFunction>(
            tag.attr('totalsRowFunction'),
            TOTALS_ROW_FUNCTIONS,
            'tableColumn',
            'totalsRowFunction',
            partPath,
        ),
        totalsRowLabel: decodeOptionalXstring(tag.attr('totalsRowLabel')),
        queryTableFieldId: parseOptionalUint(
            tag.attr('queryTableFieldId'),
            'tableColumn',
            'queryTableFieldId',
            partPath,
        ),
        headerRowDxfId: parseOptionalUint(
            tag.attr('headerRowDxfId'),
            'tableColumn',
            'headerRowDxfId',
            partPath,
        ),
        dataDxfId: parseOptionalUint(tag.attr('dataDxfId'), 'tableColumn', 'dataDxfId', partPath),
        totalsRowDxfId: parseOptionalUint(
            tag.attr('totalsRowDxfId'),
            'tableColumn',
            'totalsRowDxfId',
            partPath,
        ),
        headerRowCellStyle: decodeOptionalXstring(tag.attr('headerRowCellStyle')),
        dataCellStyle: decodeOptionalXstring(tag.attr('dataCellStyle')),
        totalsRowCellStyle: decodeOptionalXstring(tag.attr('totalsRowCellStyle')),
        calculatedColumnFormula,
        totalsRowFormula,
        xmlColumnPr,
        extLst,
    };
}

function readXmlColumnPr(r: XmlReader, tag: XmlStartTag, partPath: string): XmlColumnPr {
    const rawMapId = tag.attr('mapId');
    const mapId = rawMapId !== undefined ? parseUnsignedInt(rawMapId) : undefined;
    if (mapId === undefined) {
        throw new XlsxError(
            'INVALID_TABLE',
            `Invalid or missing mapId ${JSON.stringify(rawMapId)} on <xmlColumnPr> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawXpath = tag.attr('xpath');
    if (rawXpath === undefined) {
        throw new XlsxError('INVALID_TABLE', `Missing xpath on <xmlColumnPr> in ${partPath}`, {
            path: partPath,
        });
    }

    const xmlDataType = tag.attr('xmlDataType');
    if (xmlDataType === undefined) {
        throw new XlsxError(
            'INVALID_TABLE',
            `Missing xmlDataType on <xmlColumnPr> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        mapId,
        xpath: decodeXstring(rawXpath),
        denormalized: parseOptionalBool(
            tag.attr('denormalized'),
            'xmlColumnPr',
            'denormalized',
            partPath,
        ),
        xmlDataType,
        extLst: readWithExtLst(r, partPath, 'INVALID_TABLE', tag),
    };
}

function readTableFormula(r: XmlReader, tag: XmlStartTag, partPath: string): TableFormula {
    return {
        array: parseOptionalBool(tag.attr('array'), tag.name, 'array', partPath),
        text: decodeXstring(r.readText()),
    };
}

function readTableStyleInfo(tag: XmlStartTag, partPath: string): TableStyleInfo {
    return {
        name: decodeOptionalXstring(tag.attr('name')),
        showFirstColumn: parseOptionalBool(
            tag.attr('showFirstColumn'),
            'tableStyleInfo',
            'showFirstColumn',
            partPath,
        ),
        showLastColumn: parseOptionalBool(
            tag.attr('showLastColumn'),
            'tableStyleInfo',
            'showLastColumn',
            partPath,
        ),
        showRowStripes: parseOptionalBool(
            tag.attr('showRowStripes'),
            'tableStyleInfo',
            'showRowStripes',
            partPath,
        ),
        showColumnStripes: parseOptionalBool(
            tag.attr('showColumnStripes'),
            'tableStyleInfo',
            'showColumnStripes',
            partPath,
        ),
    };
}

function decodeOptionalXstring(raw: string | undefined): string | undefined {
    return raw !== undefined ? decodeXstring(raw) : undefined;
}

function parseOptionalUint(
    raw: string | undefined,
    elementName: string,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_TABLE',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalBool(
    raw: string | undefined,
    elementName: string,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_TABLE',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalEnum<T extends string>(
    raw: string | undefined,
    allowed: ReadonlySet<string>,
    elementName: string,
    attrName: string,
    partPath: string,
): T | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!allowed.has(raw)) {
        throw new XlsxError(
            'INVALID_TABLE',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw as T;
}
