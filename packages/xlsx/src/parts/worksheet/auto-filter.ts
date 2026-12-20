import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import {
    parseCellRange,
    parseLenientCellRange,
    parseWholeRowOrColumnRange,
} from '../../common/cell-ref.js';
import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    isValidXmlDateTime,
    parseUnsignedInt,
    parseXmlBoolean,
    parseXmlDouble,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { MC_NS, readAlternatives } from '../shared/mce.js';
import { readRevisionUid } from '../shared/revision-uid.js';

/**
 * 图标集样式枚举（`ST_IconSetType`，ECMA-376 Part 1 §18.18.42）。
 * @public
 */
export type IconSetType =
    | '3Arrows'
    | '3ArrowsGray'
    | '3Flags'
    | '3TrafficLights1'
    | '3TrafficLights2'
    | '3Signs'
    | '3Symbols'
    | '3Symbols2'
    | '4Arrows'
    | '4ArrowsGray'
    | '4RedToBlack'
    | '4Rating'
    | '4TrafficLights'
    | '5Arrows'
    | '5ArrowsGray'
    | '5Rating'
    | '5Quarters';

/**
 * 日历类型枚举（`ST_CalendarType`，ECMA-376 Part 1 §22.9.2.1）。
 * @public
 */
export type CalendarType =
    | 'gregorian'
    | 'gregorianUs'
    | 'gregorianMeFrench'
    | 'gregorianArabic'
    | 'hijri'
    | 'hebrew'
    | 'taiwan'
    | 'japan'
    | 'thai'
    | 'korea'
    | 'saka'
    | 'gregorianXlitEnglish'
    | 'gregorianXlitFrench'
    | 'none';

/**
 * 日期分组粒度枚举（`ST_DateTimeGrouping`，ECMA-376 Part 1 §18.18.22）。
 * @public
 */
export type DateTimeGrouping = 'year' | 'month' | 'day' | 'hour' | 'minute' | 'second';

/**
 * 自定义筛选运算符枚举（`ST_FilterOperator`，ECMA-376 Part 1 §18.18.31）。
 * @public
 */
export type FilterOperator =
    | 'equal'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'notEqual'
    | 'greaterThanOrEqual'
    | 'greaterThan';

/**
 * 动态筛选类型枚举（`ST_DynamicFilterType`，ECMA-376 Part 1 §18.18.26）。
 * @public
 */
export type DynamicFilterType =
    | 'null'
    | 'aboveAverage'
    | 'belowAverage'
    | 'tomorrow'
    | 'today'
    | 'yesterday'
    | 'nextWeek'
    | 'thisWeek'
    | 'lastWeek'
    | 'nextMonth'
    | 'thisMonth'
    | 'lastMonth'
    | 'nextQuarter'
    | 'thisQuarter'
    | 'lastQuarter'
    | 'nextYear'
    | 'thisYear'
    | 'lastYear'
    | 'yearToDate'
    | 'Q1'
    | 'Q2'
    | 'Q3'
    | 'Q4'
    | 'M1'
    | 'M2'
    | 'M3'
    | 'M4'
    | 'M5'
    | 'M6'
    | 'M7'
    | 'M8'
    | 'M9'
    | 'M10'
    | 'M11'
    | 'M12';

/**
 * 排序方式枚举（`ST_SortMethod`，ECMA-376 Part 1 §18.18.73）。
 * @public
 */
export type SortMethod = 'stroke' | 'pinYin' | 'none';

/**
 * 排序依据枚举（`ST_SortBy`，ECMA-376 Part 1 §18.18.72）。
 * @public
 */
export type SortBy = 'value' | 'cellColor' | 'fontColor' | 'icon';

/** @public */
export interface Filter {
    readonly type: 'filter';
    readonly val: string | undefined;
}

/** @public */
export interface DateGroupItem {
    readonly year: number;
    readonly month: number | undefined;
    readonly day: number | undefined;
    readonly hour: number | undefined;
    readonly minute: number | undefined;
    readonly second: number | undefined;
    readonly dateTimeGrouping: DateTimeGrouping;
}

/** @public */
export interface FilterValuesChoice {
    readonly requires: string;
    readonly requiresNamespaces: readonly string[];
    /** x14:filter，按原顺序保留。 */
    readonly filters: readonly Filter[];
}

/** @public */
export interface FilterValuesFallback {
    readonly filters: readonly Filter[];
}

/** filters 内替代一组 filter 的兼容性分支。 @public */
export interface FilterValuesAlternateContent {
    readonly type: 'alternateContent';
    readonly choices: readonly FilterValuesChoice[];
    readonly fallback: FilterValuesFallback | undefined;
}

/** 值列表中的单个筛选值或一组兼容性分支。 @public */
export type FilterEntry = Filter | FilterValuesAlternateContent;

/** @public */
export interface Filters {
    readonly blank: boolean | undefined;
    readonly calendarType: CalendarType | undefined;
    /** 按 XML 声明顺序保留 filter 与 mc:AlternateContent，不选择生效分支。 */
    readonly filters: readonly FilterEntry[];
    readonly dateGroupItems: readonly DateGroupItem[];
}

/** @public */
export interface CustomFilter {
    readonly operator: FilterOperator | undefined;
    readonly val: string | undefined;
}

/** @public */
export interface CustomFilters {
    readonly and: boolean | undefined;
    readonly customFilters: readonly CustomFilter[];
}

/** @public */
export interface Top10Filter {
    readonly top: boolean | undefined;
    readonly percent: boolean | undefined;
    readonly val: number;
    readonly filterVal: number | undefined;
}

/** @public */
export interface DynamicFilter {
    readonly type: DynamicFilterType;
    readonly val: number | undefined;
    readonly valIso: string | undefined;
    readonly maxVal: number | undefined;
    readonly maxValIso: string | undefined;
}

/** @public */
export interface ColorFilter {
    readonly dxfId: number | undefined;
    readonly cellColor: boolean | undefined;
}

/** @public */
export interface IconFilter {
    readonly iconSet: IconSetType;
    readonly iconId: number | undefined;
}

/** @public */
export interface FilterColumnChoice {
    readonly requires: string;
    readonly requiresNamespaces: readonly string[];
    /** 标准 filters 容器内的 x14:filter。 */
    readonly filters: Filters | undefined;
    /** x14:customFilters。 */
    readonly customFilters: CustomFilters | undefined;
}

/** @public */
export interface FilterColumnFallback {
    readonly filters: Filters | undefined;
    readonly customFilters: CustomFilters | undefined;
}

/** filterColumn 中替代整组文本条件的兼容性分支。 @public */
export interface FilterColumnAlternateContent {
    readonly choices: readonly FilterColumnChoice[];
    readonly fallback: FilterColumnFallback | undefined;
}

/**
 * 自动筛选列条件（对应 `<filterColumn>`，ECMA-376 Part 1 §18.3.2.7）。
 * @public
 */
export interface FilterColumn {
    readonly alternateContent: FilterColumnAlternateContent | undefined;
    readonly colId: number;
    readonly hiddenButton: boolean | undefined;
    readonly showButton: boolean | undefined;
    readonly filters: Filters | undefined;
    readonly top10: Top10Filter | undefined;
    readonly customFilters: CustomFilters | undefined;
    readonly dynamicFilter: DynamicFilter | undefined;
    readonly colorFilter: ColorFilter | undefined;
    readonly iconFilter: IconFilter | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface SortCondition {
    readonly ref: string;
    readonly descending: boolean | undefined;
    readonly sortBy: SortBy | undefined;
    readonly customList: string | undefined;
    readonly dxfId: number | undefined;
    readonly iconSet: IconSetType | undefined;
    readonly iconId: number | undefined;
}

/**
 * 排序状态定义（对应 `<sortState>`，ECMA-376 Part 1 §18.3.1.92）。
 * @public
 */
export interface SortState {
    /** 普通 A1 引用规范化为大写；整行或整列简写保留原文并记录 INVALID_VALUE。 */
    readonly ref: string;
    readonly columnSort: boolean | undefined;
    readonly caseSensitive: boolean | undefined;
    readonly sortMethod: SortMethod | undefined;
    readonly sortConditions: readonly SortCondition[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 自动筛选定义（对应 `<autoFilter>`，ECMA-376 Part 1 §18.3.1.2）。
 * @public
 */
export interface AutoFilter {
    /** `xr:uid`，独立于所属工作表或表格的标识。 */
    readonly uid: string | undefined;
    readonly ref: string | undefined;
    readonly filterColumns: readonly FilterColumn[];
    readonly sortState: SortState | undefined;
    readonly extLst: readonly UnknownExtension[];
}

export const ICON_SET_TYPES = new Set<string>([
    '3Arrows',
    '3ArrowsGray',
    '3Flags',
    '3TrafficLights1',
    '3TrafficLights2',
    '3Signs',
    '3Symbols',
    '3Symbols2',
    '4Arrows',
    '4ArrowsGray',
    '4RedToBlack',
    '4Rating',
    '4TrafficLights',
    '5Arrows',
    '5ArrowsGray',
    '5Rating',
    '5Quarters',
]);

const CALENDAR_TYPES = new Set<string>([
    'gregorian',
    'gregorianUs',
    'gregorianMeFrench',
    'gregorianArabic',
    'hijri',
    'hebrew',
    'taiwan',
    'japan',
    'thai',
    'korea',
    'saka',
    'gregorianXlitEnglish',
    'gregorianXlitFrench',
    'none',
]);
const DATE_TIME_GROUPINGS = new Set<string>(['year', 'month', 'day', 'hour', 'minute', 'second']);
const FILTER_OPERATORS = new Set<string>([
    'equal',
    'lessThan',
    'lessThanOrEqual',
    'notEqual',
    'greaterThanOrEqual',
    'greaterThan',
]);
const DYNAMIC_FILTER_TYPES = new Set<string>([
    'null',
    'aboveAverage',
    'belowAverage',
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
]);
const SORT_METHODS = new Set<string>(['stroke', 'pinYin', 'none']);
const SORT_BYS = new Set<string>(['value', 'cellColor', 'fontColor', 'icon']);

/**
 * 流式读取 `<autoFilter>` 节点（供 `<worksheet>` 与 `<table>` 复用）。
 */
export function readAutoFilter(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode = 'INVALID_WORKSHEET',
    ctx?: PartParseContext,
): AutoFilter {
    const uid = readRevisionUid(tag, partPath, errorCode);
    const rawRef = tag.attr('ref');
    let ref: string | undefined;
    if (rawRef !== undefined) {
        const parsed = parseLenientCellRange(rawRef);
        if (parsed === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid ref ${JSON.stringify(rawRef)} on <autoFilter> in ${partPath}`,
                { path: partPath, cellRef: rawRef },
            );
        }
        if (parsed.hadAbsolute) {
            ctx?.warn(
                'INVALID_VALUE',
                `Absolute cell reference ${JSON.stringify(rawRef)} on <autoFilter>/@ref in ${partPath}`,
                { element: 'autoFilter', attribute: 'ref', rawValue: rawRef },
            );
            ref = rawRef;
        } else {
            ref = parsed.range.ref;
        }
    }

    const filterColumns: FilterColumn[] = [];
    let sortState: SortState | undefined;
    let extLst: readonly UnknownExtension[] | undefined;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (extLst !== undefined) {
            throw new XlsxError(
                errorCode,
                `Unexpected <${child.name}> after <extLst> inside <autoFilter> in ${partPath}`,
                { path: partPath },
            );
        }
        switch (child.name) {
            case 'filterColumn':
                if (sortState !== undefined) {
                    throw new XlsxError(
                        errorCode,
                        `Invalid element order: <filterColumn> must precede <sortState> inside <autoFilter> in ${partPath}`,
                        { path: partPath },
                    );
                }
                filterColumns.push(readFilterColumn(r, child, partPath, errorCode));
                break;
            case 'sortState':
                if (sortState !== undefined) {
                    throw new XlsxError(
                        errorCode,
                        `Duplicate <sortState> inside <autoFilter> in ${partPath}`,
                        { path: partPath },
                    );
                }
                sortState = readSortState(r, child, partPath, errorCode, ctx);
                break;
            case 'extLst':
                extLst = readExtLst(r, isSpreadsheetNs, errorCode, partPath);
                break;
        }
    });

    return { uid, ref, filterColumns, sortState, extLst: extLst ?? [] };
}

/**
 * 流式读取 `<sortState>` 节点（供 `<autoFilter>` 与 `<table>` 复用）。
 */
export function readSortState(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode = 'INVALID_WORKSHEET',
    ctx?: PartParseContext,
): SortState {
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError(errorCode, `Missing ref on <sortState> in ${partPath}`, {
            path: partPath,
        });
    }
    const range = parseCellRange(rawRef);
    if (range === undefined) {
        if (!parseWholeRowOrColumnRange(rawRef)) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid ref ${JSON.stringify(rawRef)} on <sortState> in ${partPath}`,
                { path: partPath, cellRef: rawRef },
            );
        }
        ctx?.warn(
            'INVALID_VALUE',
            `Whole-row or whole-column reference ${JSON.stringify(rawRef)} on <sortState>/@ref in ${partPath}`,
            { element: 'sortState', attribute: 'ref', rawValue: rawRef },
        );
    }

    const sortConditions: SortCondition[] = [];
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (extLst !== undefined) {
            throw new XlsxError(
                errorCode,
                `Unexpected <${child.name}> after <extLst> inside <sortState> in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, errorCode, partPath);
            return;
        }
        if (child.name !== 'sortCondition') {
            return;
        }
        if (sortConditions.length >= 64) {
            throw new XlsxError(
                errorCode,
                `Too many <sortCondition> elements inside <sortState> in ${partPath}`,
                { path: partPath },
            );
        }
        sortConditions.push(
            readSortCondition<IconSetType>(child, partPath, errorCode, ICON_SET_TYPES),
        );
    });

    return {
        ref: range?.ref ?? rawRef,
        columnSort: parseOptionalBool(
            tag.attr('columnSort'),
            'sortState',
            'columnSort',
            partPath,
            errorCode,
        ),
        caseSensitive: parseOptionalBool(
            tag.attr('caseSensitive'),
            'sortState',
            'caseSensitive',
            partPath,
            errorCode,
        ),
        sortMethod: parseOptionalEnum<SortMethod>(
            tag.attr('sortMethod'),
            SORT_METHODS,
            'sortState',
            'sortMethod',
            partPath,
            errorCode,
        ),
        sortConditions,
        extLst: extLst ?? [],
    };
}

export function readSortCondition<T extends string>(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
    iconSets: ReadonlySet<string>,
) {
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError(errorCode, `Missing ref on <sortCondition> in ${partPath}`, {
            path: partPath,
        });
    }
    const range = parseCellRange(rawRef);
    if (range === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid ref ${JSON.stringify(rawRef)} on <sortCondition> in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }
    const rawCustomList = tag.attr('customList');
    return {
        ref: range.ref,
        descending: parseOptionalBool(
            tag.attr('descending'),
            'sortCondition',
            'descending',
            partPath,
            errorCode,
        ),
        sortBy: parseOptionalEnum<SortBy>(
            tag.attr('sortBy'),
            SORT_BYS,
            'sortCondition',
            'sortBy',
            partPath,
            errorCode,
        ),
        customList: rawCustomList !== undefined ? decodeXstring(rawCustomList) : undefined,
        dxfId: parseOptionalUint(tag.attr('dxfId'), 'sortCondition', 'dxfId', partPath, errorCode),
        iconSet: parseOptionalEnum<T>(
            tag.attr('iconSet'),
            iconSets,
            'sortCondition',
            'iconSet',
            partPath,
            errorCode,
        ),
        iconId: parseOptionalUint(
            tag.attr('iconId'),
            'sortCondition',
            'iconId',
            partPath,
            errorCode,
        ),
    };
}

function isFilterNamespace(ns: string | undefined) {
    return isSpreadsheetNs(ns) || ns === X14;
}

function readColumnAlternatives(
    r: XmlReader,
    hostNs: string | undefined,
    tag: XmlStartTag,
    path: string,
    code: XlsxErrorCode,
): FilterColumnAlternateContent | undefined {
    // 命名工作表视图的 filter 容器属于扩展命名空间，其条件仍属于 SpreadsheetML。
    const matchesHost = (ns: string | undefined) =>
        hostNs === undefined ? isSpreadsheetNs(ns) : ns === hostNs;
    let recognized = false;
    const alt = readAlternatives(
        r,
        tag,
        path,
        code,
        isFilterNamespace,
        () => {
            let filters: Filters | undefined;
            let customFilters: CustomFilters | undefined;
            let conditions = 0;
            r.readChildren((child) => {
                if (!isFilterNamespace(child.namespace)) return;
                conditions++;
                if (isSpreadsheetNs(child.namespace) && child.name === 'filters') {
                    const list = readFilters(r, child, path, code, 'choice');
                    if (list.filters.length) {
                        if (!matchesHost(child.namespace))
                            throw new XlsxError(code, `Inconsistent filters namespace in ${path}`, {
                                path,
                            });
                        filters = list;
                    }
                } else if (child.namespace === X14 && child.name === 'customFilters') {
                    customFilters = readCustomFilters(r, child, path, code);
                }
            });
            if (filters || customFilters) {
                if (conditions > 1)
                    throw new XlsxError(code, `Multiple conditions in mc:Choice in ${path}`, {
                        path,
                    });
                recognized = true;
            }
            return { filters, customFilters };
        },
        () => {
            let filters: Filters | undefined;
            let customFilters: CustomFilters | undefined;
            // 仅凭回退无法区分长文本和未建模的图标等条件。
            if (recognized)
                r.readChildren((child) => {
                    if (!isFilterNamespace(child.namespace)) return;
                    if (!filters && !customFilters && matchesHost(child.namespace)) {
                        if (child.name === 'filters') {
                            filters = readFilters(r, child, path, code, 'fallback');
                            return;
                        }
                        if (child.name === 'customFilters') {
                            customFilters = readCustomFilters(r, child, path, code, 'fallback');
                            return;
                        }
                    }
                    throw new XlsxError(
                        code,
                        `Unexpected <${child.name}> in mc:Fallback in ${path}`,
                        { path },
                    );
                });
            return { filters, customFilters };
        },
    );
    return recognized ? alt : undefined;
}

function readFilterValue(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: XlsxErrorCode,
    inBranch: boolean,
) {
    if (inBranch) {
        r.readChildren((child) => {
            throw new XlsxError(
                code,
                `Unexpected <${child.name}> inside <${tag.name}> in ${path}`,
                {
                    path,
                },
            );
        });
    }
    const raw = tag.attr('val');
    return raw === undefined ? undefined : decodeXstring(raw);
}

function readFilter(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: XlsxErrorCode,
    inBranch: boolean,
): Filter {
    return { type: 'filter', val: readFilterValue(r, tag, path, code, inBranch) };
}

function readFilterValues(
    r: XmlReader,
    namespace: string | undefined,
    path: string,
    code: XlsxErrorCode,
) {
    const filters: Filter[] = [];
    let other = false;
    r.readChildren((child) => {
        if (!isFilterNamespace(child.namespace)) return;
        if (child.name === 'filter' && child.namespace === namespace)
            filters.push(readFilter(r, child, path, code, true));
        else other = true;
    });
    if (other && (namespace !== X14 || filters.length))
        throw new XlsxError(code, `Unexpected element in filter values in ${path}`, { path });
    return { filters };
}

export function readFilterColumn(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
    onUnknownAlternate?: () => void,
): FilterColumn {
    const rawColId = tag.attr('colId');
    const colId = rawColId !== undefined ? parseUnsignedInt(rawColId) : undefined;
    if (colId === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing colId ${JSON.stringify(rawColId)} on <filterColumn> in ${partPath}`,
            { path: partPath },
        );
    }

    let alternateContent: FilterColumnAlternateContent | undefined;
    let filters: Filters | undefined;
    let top10: Top10Filter | undefined;
    let customFilters: CustomFilters | undefined;
    let dynamicFilter: DynamicFilter | undefined;
    let colorFilter: ColorFilter | undefined;
    let iconFilter: IconFilter | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let hasRule = false;

    const claimRule = (): void => {
        if (hasRule) {
            throw new XlsxError(
                errorCode,
                `Multiple filter definitions inside <filterColumn> in ${partPath}`,
                { path: partPath },
            );
        }
        hasRule = true;
    };

    r.readChildren((child) => {
        if (child.namespace === MC_NS && child.name === 'AlternateContent') {
            const alt = readColumnAlternatives(
                r,
                isSpreadsheetNs(tag.namespace) ? tag.namespace : undefined,
                child,
                partPath,
                errorCode,
            );
            if (alt) {
                claimRule();
                alternateContent = alt;
            } else onUnknownAlternate?.();
            return;
        }
        if (!isSpreadsheetNs(child.namespace)) {
            if (child.namespace === tag.namespace)
                throw new XlsxError(
                    errorCode,
                    `Unexpected <${child.name}> inside <${tag.name}> in ${partPath}`,
                    { path: partPath },
                );
            return;
        }
        switch (child.name) {
            case 'filters':
                claimRule();
                filters = readFilters(r, child, partPath, errorCode);
                break;
            case 'top10':
                claimRule();
                top10 = readTop10(child, partPath, errorCode);
                break;
            case 'customFilters':
                claimRule();
                customFilters = readCustomFilters(r, child, partPath, errorCode);
                break;
            case 'dynamicFilter':
                claimRule();
                dynamicFilter = readDynamicFilter(child, partPath, errorCode);
                break;
            case 'colorFilter':
                claimRule();
                colorFilter = readColorFilter(child, partPath, errorCode);
                break;
            case 'iconFilter':
                claimRule();
                iconFilter = readIconFilter(child, partPath, errorCode);
                break;
            case 'extLst':
                // CT_FilterColumn 将扩展列表与标准筛选条件放在同一个 choice 中。
                claimRule();
                extLst = readExtLst(r, isSpreadsheetNs, errorCode, partPath);
                break;
            default:
                if (!isSpreadsheetNs(tag.namespace))
                    throw new XlsxError(
                        errorCode,
                        `Unexpected <${child.name}> inside <${tag.name}> in ${partPath}`,
                        { path: partPath },
                    );
        }
    });

    return {
        colId,
        alternateContent,
        hiddenButton: parseOptionalBool(
            tag.attr('hiddenButton'),
            'filterColumn',
            'hiddenButton',
            partPath,
            errorCode,
        ),
        showButton: parseOptionalBool(
            tag.attr('showButton'),
            'filterColumn',
            'showButton',
            partPath,
            errorCode,
        ),
        filters,
        top10,
        customFilters,
        dynamicFilter,
        colorFilter,
        iconFilter,
        extLst,
    };
}

function readFilters(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
    position: 'direct' | 'choice' | 'fallback' = 'direct',
): Filters {
    const filters: FilterEntry[] = [];
    const dateGroupItems: DateGroupItem[] = [];

    const extended = position === 'choice';
    let unexpected: string | undefined;
    r.readChildren((child) => {
        const standard =
            position === 'direct'
                ? isSpreadsheetNs(child.namespace)
                : child.namespace === tag.namespace;
        if (standard && child.name === 'dateGroupItem') {
            dateGroupItems.push(readDateGroupItem(child, partPath, errorCode));
            return;
        }
        if (!extended && child.namespace === MC_NS && child.name === 'AlternateContent') {
            let recognized = false;
            const alt = readAlternatives(
                r,
                child,
                partPath,
                errorCode,
                isFilterNamespace,
                () => {
                    const values = readFilterValues(r, X14, partPath, errorCode);
                    if (values.filters.length) recognized = true;
                    return values;
                },
                () =>
                    recognized
                        ? readFilterValues(r, tag.namespace, partPath, errorCode)
                        : { filters: [] },
            );
            if (!recognized) return;
            filters.push({ type: 'alternateContent', ...alt });
        } else if (child.name === 'filter' && (extended ? child.namespace === X14 : standard)) {
            filters.push(readFilter(r, child, partPath, errorCode, position !== 'direct'));
        } else {
            if (position !== 'direct' && isFilterNamespace(child.namespace))
                unexpected = child.name;
            return;
        }
        if (dateGroupItems.length)
            throw new XlsxError(
                errorCode,
                `Invalid element order: <filter> must precede <dateGroupItem> inside <filters> in ${partPath}`,
                { path: partPath },
            );
    });
    // 只对已识别的文本分支校验子元素，未知 Choice 仍由 XML Tree 提供。
    if (unexpected && (!extended || filters.length))
        throw new XlsxError(
            errorCode,
            `Unexpected <${unexpected}> inside <filters> in ${partPath}`,
            {
                path: partPath,
            },
        );

    return {
        blank: parseOptionalBool(tag.attr('blank'), 'filters', 'blank', partPath, errorCode),
        calendarType: parseOptionalEnum<CalendarType>(
            tag.attr('calendarType'),
            CALENDAR_TYPES,
            'filters',
            'calendarType',
            partPath,
            errorCode,
        ),
        filters,
        dateGroupItems,
    };
}

function readDateGroupItem(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
): DateGroupItem {
    const rawYear = tag.attr('year');
    const year = rawYear !== undefined ? parseUnsignedShort(rawYear) : undefined;
    if (year === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing year ${JSON.stringify(rawYear)} on <dateGroupItem> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawGrouping = tag.attr('dateTimeGrouping');
    if (rawGrouping === undefined || !DATE_TIME_GROUPINGS.has(rawGrouping)) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing dateTimeGrouping ${JSON.stringify(rawGrouping)} on <dateGroupItem> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        year,
        month: parseOptionalUnsignedShort(tag.attr('month'), 'month', partPath, errorCode),
        day: parseOptionalUnsignedShort(tag.attr('day'), 'day', partPath, errorCode),
        hour: parseOptionalUnsignedShort(tag.attr('hour'), 'hour', partPath, errorCode),
        minute: parseOptionalUnsignedShort(tag.attr('minute'), 'minute', partPath, errorCode),
        second: parseOptionalUnsignedShort(tag.attr('second'), 'second', partPath, errorCode),
        dateTimeGrouping: rawGrouping as DateTimeGrouping,
    };
}

function readCustomFilters(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
    position: 'direct' | 'fallback' = 'direct',
): CustomFilters {
    const customFilters: CustomFilter[] = [];
    const inBranch = tag.namespace === X14 || position === 'fallback';
    r.readChildren((child) => {
        if (inBranch) {
            if (child.namespace !== tag.namespace || child.name !== 'customFilter')
                throw new XlsxError(
                    errorCode,
                    `Unexpected <${child.name}> in <customFilters> in ${partPath}`,
                    { path: partPath },
                );
        } else if (!isSpreadsheetNs(child.namespace) || child.name !== 'customFilter') return;
        if (customFilters.length >= 2) {
            throw new XlsxError(
                errorCode,
                `Too many <customFilter> elements inside <customFilters> in ${partPath}`,
                { path: partPath },
            );
        }
        customFilters.push({
            operator: parseOptionalEnum<FilterOperator>(
                child.attr('operator'),
                FILTER_OPERATORS,
                'customFilter',
                'operator',
                partPath,
                errorCode,
            ),
            val: readFilterValue(r, child, partPath, errorCode, inBranch),
        });
    });

    if (customFilters.length === 0) {
        throw new XlsxError(
            errorCode,
            `<customFilters> requires at least one <customFilter> child in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        and: parseOptionalBool(tag.attr('and'), 'customFilters', 'and', partPath, errorCode),
        customFilters,
    };
}

function readTop10(tag: XmlStartTag, partPath: string, errorCode: XlsxErrorCode): Top10Filter {
    const rawVal = tag.attr('val');
    const val = rawVal !== undefined ? parseXmlDouble(rawVal) : undefined;
    if (val === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing val ${JSON.stringify(rawVal)} on <top10> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        top: parseOptionalBool(tag.attr('top'), 'top10', 'top', partPath, errorCode),
        percent: parseOptionalBool(tag.attr('percent'), 'top10', 'percent', partPath, errorCode),
        val,
        filterVal: parseOptionalDouble(
            tag.attr('filterVal'),
            'top10',
            'filterVal',
            partPath,
            errorCode,
        ),
    };
}

function readDynamicFilter(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
): DynamicFilter {
    const rawType = tag.attr('type');
    if (rawType === undefined || !DYNAMIC_FILTER_TYPES.has(rawType)) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing type ${JSON.stringify(rawType)} on <dynamicFilter> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        type: rawType as DynamicFilterType,
        val: parseOptionalDouble(tag.attr('val'), 'dynamicFilter', 'val', partPath, errorCode),
        valIso: parseOptionalDateTime(tag.attr('valIso'), 'valIso', partPath, errorCode),
        maxVal: parseOptionalDouble(
            tag.attr('maxVal'),
            'dynamicFilter',
            'maxVal',
            partPath,
            errorCode,
        ),
        maxValIso: parseOptionalDateTime(tag.attr('maxValIso'), 'maxValIso', partPath, errorCode),
    };
}

function readColorFilter(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
): ColorFilter {
    return {
        dxfId: parseOptionalUint(tag.attr('dxfId'), 'colorFilter', 'dxfId', partPath, errorCode),
        cellColor: parseOptionalBool(
            tag.attr('cellColor'),
            'colorFilter',
            'cellColor',
            partPath,
            errorCode,
        ),
    };
}

function readIconFilter(tag: XmlStartTag, partPath: string, errorCode: XlsxErrorCode): IconFilter {
    const rawIconSet = tag.attr('iconSet');
    if (rawIconSet === undefined || !ICON_SET_TYPES.has(rawIconSet)) {
        throw new XlsxError(
            errorCode,
            `Invalid or missing iconSet ${JSON.stringify(rawIconSet)} on <iconFilter> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        iconSet: rawIconSet as IconSetType,
        iconId: parseOptionalUint(tag.attr('iconId'), 'iconFilter', 'iconId', partPath, errorCode),
    };
}

function parseUnsignedShort(raw: string): number | undefined {
    const n = parseUnsignedInt(raw);
    return n !== undefined && n <= 65535 ? n : undefined;
}

function parseOptionalUnsignedShort(
    raw: string | undefined,
    attrName: string,
    partPath: string,
    errorCode: XlsxErrorCode,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedShort(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid ${attrName} ${JSON.stringify(raw)} on <dateGroupItem> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalDateTime(
    raw: string | undefined,
    attrName: string,
    partPath: string,
    errorCode: XlsxErrorCode,
): string | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!isValidXmlDateTime(raw)) {
        throw new XlsxError(
            errorCode,
            `Invalid dateTime ${attrName} ${JSON.stringify(raw)} on <dynamicFilter> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw;
}

function parseOptionalDouble(
    raw: string | undefined,
    elementName: string,
    attrName: string,
    partPath: string,
    errorCode: XlsxErrorCode,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlDouble(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            errorCode,
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalUint(
    raw: string | undefined,
    elementName: string,
    attrName: string,
    partPath: string,
    errorCode: XlsxErrorCode,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            errorCode,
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
    errorCode: XlsxErrorCode,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            errorCode,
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
    errorCode: XlsxErrorCode,
): T | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!allowed.has(raw)) {
        throw new XlsxError(
            errorCode,
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw as T;
}
