import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseSignedInt, parseUnsignedInt } from '../../common/xml-attr.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readAutoFilter } from '../worksheet/auto-filter.js';
import type { AutoFilter } from '../worksheet/auto-filter.js';
import { invalid, optional, required } from './attributes.js';

const FILTER_TYPES = [
    'unknown',
    'count',
    'percent',
    'sum',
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
    'yesterday',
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
    'yearToDate',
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

/** 透视表高级筛选类型（ECMA-376 Part 1 §18.18.59）。
 * @public
 */
export type PivotFilterType = (typeof FILTER_TYPES)[number];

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
    readonly extLst: readonly UnknownExtension[];
}

/** 高级筛选集合（§18.10.1.34），保留声明的 count 和文件顺序。
 * @public
 */
export interface PivotFilters {
    readonly count: number | undefined;
    readonly filters: readonly PivotFilter[];
}

export function readPivotFilters(r: XmlReader, tag: XmlStartTag, path: string): PivotFilters {
    const count = optional(tag, path, 'count', parseUnsignedInt);
    const filters: PivotFilter[] = [];
    const ids = new Set<number>();
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'filter') throw invalid(path, 'Expected <filter> in <filters>');
        const filter = readFilter(r, child, path);
        if (ids.has(filter.id)) throw invalid(path, `Duplicate pivot filter id ${filter.id}`);
        ids.add(filter.id);
        filters.push(filter);
    });
    return { count, filters };
}

function readFilter(r: XmlReader, tag: XmlStartTag, path: string): PivotFilter {
    const attrs = {
        fld: required(tag, path, 'fld', parseUnsignedInt),
        mpFld: optional(tag, path, 'mpFld', parseUnsignedInt),
        type: required(tag, path, 'type', (raw) => FILTER_TYPES.find((type) => type === raw)),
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
            autoFilter = readAutoFilter(r, child, path, 'INVALID_PIVOT_TABLE');
        else if (child.name === 'extLst' && autoFilter && !extLst)
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PIVOT_TABLE', path);
        else throw invalid(path, `Unexpected or out-of-order <${child.name}> in pivot filter`);
    });
    if (!autoFilter) throw invalid(path, 'Missing <autoFilter> in pivot filter');
    return { ...attrs, autoFilter, extLst: extLst ?? [] };
}
