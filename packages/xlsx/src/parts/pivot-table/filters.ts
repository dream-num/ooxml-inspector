import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { X15, isSpreadsheetNs } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { invalid, optional, required } from '../shared/pivot-attributes.js';
import { readAutoFilter } from '../worksheet/auto-filter.js';
import type { AutoFilter } from '../worksheet/auto-filter.js';

const PIVOT_FILTER_URI = '{0605FD5F-26C8-4AEB-8148-2DB25E43C511}';

// [MS-XLSX] §2.6.95 的清单包含 percent 和 sum，但不含 yesterday 和 yearToDate。
const WHOLE_DAY_TYPES = [
    'percent',
    'sum',
    'dateEqual',
    'dateNotEqual',
    'dateOlderThan',
    'dateOlderThanOrEqual',
    'dateNewerThan',
    'dateNewerThanOrEqual',
    'dateBetween',
    'dateNotBetween',
    'tomorrow',
    'today',
    'nextWeek',
    'thisWeek',
    'lastWeek',
    'nextMonth',
    'thisMonth',
    'lastMonth',
    'nextQuarter',
    'thisQuarter',
    'lastQuarter',
    'nextYear',
    'thisYear',
    'lastYear',
    'Q1',
    'Q2',
    'Q3',
    'Q4',
    'M1',
    'M2',
    'M3',
    'M4',
    'M5',
    'M6',
    'M7',
    'M8',
    'M9',
    'M10',
    'M11',
    'M12',
] as const;

const FILTER_TYPES = [
    ...WHOLE_DAY_TYPES,
    'unknown',
    'count',
    'captionEqual',
    'captionNotEqual',
    'captionBeginsWith',
    'captionNotBeginsWith',
    'captionEndsWith',
    'captionNotEndsWith',
    'captionContains',
    'captionNotContains',
    'captionGreaterThan',
    'captionGreaterThanOrEqual',
    'captionLessThan',
    'captionLessThanOrEqual',
    'captionBetween',
    'captionNotBetween',
    'valueEqual',
    'valueNotEqual',
    'valueGreaterThan',
    'valueGreaterThanOrEqual',
    'valueLessThan',
    'valueLessThanOrEqual',
    'valueBetween',
    'valueNotBetween',
    'yesterday',
    'yearToDate',
] as const;

/** 透视表高级筛选类型（ECMA-376 Part 1 §18.18.59）。
 * @public
 */
export type PivotFilterType = (typeof FILTER_TYPES)[number];

export function parsePivotFilterType(raw: string): PivotFilterType | undefined {
    return FILTER_TYPES.find((type) => type === raw);
}

/** 透视表高级筛选的整日开关（x15:pivotFilter，[MS-XLSX] §2.6.95）。
 * @public
 */
export interface X15PivotFilterExtension {
    readonly type: 'pivotFilter';
    readonly uri: string;
    readonly useWholeDay: boolean;
}

/** 单条透视表高级筛选的扩展。
 * @public
 */
export type PivotFilterExtension = X15PivotFilterExtension | UnknownExtension;

/** 透视表高级筛选（§18.10.1.33）。索引和条件均取自当前定义。
 * @public
 */
export interface PivotFilter {
    readonly fld: number;
    readonly mpFld: number | undefined;
    readonly type: PivotFilterType;
    readonly evalOrder: number | undefined;
    readonly id: number;
    readonly iMeasureHier: number | undefined;
    readonly iMeasureFld: number | undefined;
    readonly name: string | undefined;
    readonly description: string | undefined;
    readonly stringValue1: string | undefined;
    readonly stringValue2: string | undefined;
    readonly autoFilter: AutoFilter;
    readonly extLst: readonly PivotFilterExtension[];
}

/** 高级筛选集合（§18.10.1.34），保留声明的 count 和文件顺序。
 * @public
 */
export interface PivotFilters {
    readonly count: number | undefined;
    readonly filters: readonly PivotFilter[];
}

export function readPivotFilters(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    ctx?: PartParseContext,
): PivotFilters {
    const count = optional(tag, path, 'count', parseUnsignedInt);
    const filters: PivotFilter[] = [];
    const ids = new Set<number>();
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'filter') throw invalid(path, 'Expected <filter> in <filters>');
        const filter = readFilter(r, child, path, ctx);
        if (ids.has(filter.id)) throw invalid(path, `Duplicate pivot filter id ${filter.id}`);
        ids.add(filter.id);
        filters.push(filter);
    });
    return { count, filters };
}

function readFilter(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    ctx?: PartParseContext,
): PivotFilter {
    const attrs = {
        fld: required(tag, path, 'fld', parseUnsignedInt),
        mpFld: optional(tag, path, 'mpFld', parseUnsignedInt),
        type: required(tag, path, 'type', parsePivotFilterType),
        evalOrder: optional(tag, path, 'evalOrder', parseSignedInt),
        id: required(tag, path, 'id', parseUnsignedInt),
        iMeasureHier: optional(tag, path, 'iMeasureHier', parseUnsignedInt),
        iMeasureFld: optional(tag, path, 'iMeasureFld', parseUnsignedInt),
        name: optional(tag, path, 'name', decodeXstring),
        description: optional(tag, path, 'description', decodeXstring),
        stringValue1: optional(tag, path, 'stringValue1', decodeXstring),
        stringValue2: optional(tag, path, 'stringValue2', decodeXstring),
    };
    let autoFilter: AutoFilter | undefined;
    let extLst: PivotFilter['extLst'] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name === 'autoFilter' && !autoFilter)
            autoFilter = readAutoFilter(r, child, path, 'INVALID_PIVOT_TABLE', ctx);
        else if (child.name === 'extLst' && autoFilter && !extLst)
            extLst = readFilterExtensions(r, attrs.type, path);
        else throw invalid(path, `Unexpected or out-of-order <${child.name}> in pivot filter`);
    });
    if (!autoFilter) throw invalid(path, 'Missing <autoFilter> in pivot filter');
    return { ...attrs, autoFilter, extLst: extLst ?? [] };
}

function readFilterExtensions(
    r: XmlReader,
    type: PivotFilterType,
    path: string,
): readonly PivotFilterExtension[] {
    return readExtLst<X15PivotFilterExtension>(
        r,
        isSpreadsheetNs,
        'INVALID_PIVOT_TABLE',
        path,
        (reader, _tag, uri) => {
            if (uri === undefined || uri.toUpperCase() !== PIVOT_FILTER_URI) return undefined;
            const useWholeDay = readExtensionChild(
                reader,
                X15,
                'pivotFilter',
                path,
                (child) => {
                    const value = required(child, path, 'useWholeDay', parseXmlBoolean);
                    reader.readChildren(() => {
                        throw invalid(path, 'Unexpected child of <x15:pivotFilter>');
                    });
                    return value;
                },
                'INVALID_PIVOT_TABLE',
            );
            if (useWholeDay && !WHOLE_DAY_TYPES.some((allowed) => allowed === type)) {
                throw invalid(path, `useWholeDay must be false for pivot filter type ${type}`);
            }
            return { type: 'pivotFilter', uri, useWholeDay };
        },
    );
}
