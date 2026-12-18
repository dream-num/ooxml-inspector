import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import { readOptionalCount } from './count.js';

/**
 * 表格样式元素区域类型枚举（`ST_TableStyleType`，ECMA-376 Part 1 §18.18.77）。
 * @public
 */
export type TableStyleType =
    | 'wholeTable'
    | 'headerRow'
    | 'totalRow'
    | 'firstColumn'
    | 'lastColumn'
    | 'firstRowStripe'
    | 'secondRowStripe'
    | 'firstColumnStripe'
    | 'secondColumnStripe'
    | 'firstHeaderCell'
    | 'lastHeaderCell'
    | 'firstTotalCell'
    | 'lastTotalCell'
    | 'firstSubtotalColumn'
    | 'secondSubtotalColumn'
    | 'thirdSubtotalColumn'
    | 'firstSubtotalRow'
    | 'secondSubtotalRow'
    | 'thirdSubtotalRow'
    | 'blankRow'
    | 'firstColumnSubheading'
    | 'secondColumnSubheading'
    | 'thirdColumnSubheading'
    | 'firstRowSubheading'
    | 'secondRowSubheading'
    | 'thirdRowSubheading'
    | 'pageFieldLabels'
    | 'pageFieldValues';

/**
 * 表样式区域规则（对应 `<tableStyleElement>`，ECMA-376 Part 1 §18.8.41）。
 * @public
 */
export interface TableStyleElement {
    readonly type: TableStyleType;
    readonly size: number | undefined;
    readonly dxfId: number | undefined;
}

/**
 * 自定义表格/透视表样式（对应 `<tableStyle>`，ECMA-376 Part 1 §18.8.40）。
 * @public
 */
export interface TableStyle {
    readonly name: string;
    /** 表样式自身的修订标识（xr9:uid）。 */
    readonly uid: string | undefined;
    /** 声明的区域规则数，实际条数见 tableStyleElements.length。 */
    readonly count: number | undefined;
    readonly pivot: boolean | undefined;
    readonly table: boolean | undefined;
    readonly tableStyleElements: readonly TableStyleElement[];
}

/**
 * 表格样式集合容器（对应 `<tableStyles>`，ECMA-376 Part 1 §18.8.42）。
 * @public
 */
export interface TableStyles {
    /** 声明的样式数，实际条数见 tableStyles.length。 */
    readonly count: number | undefined;
    readonly defaultTableStyle: string | undefined;
    readonly defaultPivotStyle: string | undefined;
    readonly tableStyles: readonly TableStyle[];
}

const TABLE_STYLE_TYPES = new Set<string>([
    'wholeTable',
    'headerRow',
    'totalRow',
    'firstColumn',
    'lastColumn',
    'firstRowStripe',
    'secondRowStripe',
    'firstColumnStripe',
    'secondColumnStripe',
    'firstHeaderCell',
    'lastHeaderCell',
    'firstTotalCell',
    'lastTotalCell',
    'firstSubtotalColumn',
    'secondSubtotalColumn',
    'thirdSubtotalColumn',
    'firstSubtotalRow',
    'secondSubtotalRow',
    'thirdSubtotalRow',
    'blankRow',
    'firstColumnSubheading',
    'secondColumnSubheading',
    'thirdColumnSubheading',
    'firstRowSubheading',
    'secondRowSubheading',
    'thirdRowSubheading',
    'pageFieldLabels',
    'pageFieldValues',
]);

/**
 * 流式读取 `<tableStyles>` 容器节点。
 */
export function readTableStyles(r: XmlReader, tag: XmlStartTag, partPath: string): TableStyles {
    const count = readOptionalCount(tag, partPath);
    const defaultTableStyle = tag.attr('defaultTableStyle');
    const defaultPivotStyle = tag.attr('defaultPivotStyle');

    const tableStyles: TableStyle[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'tableStyle')) {
            return;
        }
        tableStyles.push(readTableStyle(r, child, partPath));
    });

    return {
        count,
        defaultTableStyle,
        defaultPivotStyle,
        tableStyles,
    };
}

function readTableStyle(r: XmlReader, tag: XmlStartTag, partPath: string): TableStyle {
    const name = tag.attr('name');
    if (name === undefined) {
        throw new XlsxError('INVALID_STYLES', `Missing name on <tableStyle> in ${partPath}`, {
            path: partPath,
        });
    }

    const count = readOptionalCount(tag, partPath);
    const uid = readRevisionUid(tag, partPath, 'INVALID_STYLES');
    const pivot = parseOptionalBool(tag.attr('pivot'), 'pivot', partPath);
    const table = parseOptionalBool(tag.attr('table'), 'table', partPath);

    const tableStyleElements: TableStyleElement[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'tableStyleElement')) {
            return;
        }
        tableStyleElements.push(readTableStyleElement(child, partPath));
    });

    return { name, uid, count, pivot, table, tableStyleElements };
}

function readTableStyleElement(tag: XmlStartTag, partPath: string): TableStyleElement {
    const rawType = tag.attr('type');
    if (rawType === undefined || !TABLE_STYLE_TYPES.has(rawType)) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid or missing type ${JSON.stringify(rawType)} on <tableStyleElement> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawSize = tag.attr('size');
    let size: number | undefined;
    if (rawSize !== undefined) {
        size = parseUnsignedInt(rawSize);
        if (size === undefined) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid size ${JSON.stringify(rawSize)} on <tableStyleElement> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const rawDxfId = tag.attr('dxfId');
    let dxfId: number | undefined;
    if (rawDxfId !== undefined) {
        dxfId = parseUnsignedInt(rawDxfId);
        if (dxfId === undefined) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid dxfId ${JSON.stringify(rawDxfId)} on <tableStyleElement> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return {
        type: rawType as TableStyleType,
        size,
        dxfId,
    };
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <tableStyle> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
