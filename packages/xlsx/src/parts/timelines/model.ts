import type { XmlPartModel } from '../../common/part-base.js';
import type { PivotFilterType } from '../pivot-table/filters.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import type { AutoFilter } from '../worksheet/auto-filter.js';

/** 工作表的时间线视图集合（[MS-XLSX] §2.1.8）。 @public */
export interface TimelinesPart extends XmlPartModel {
    readonly timelines: readonly Timeline[];
}

/** 时间线视图。cache 保留缓存名称。两个级别分别对应显示和选择（§2.6.111）。 @public */
export interface Timeline {
    readonly name: string;
    readonly uid: string | undefined;
    readonly cache: string;
    readonly caption: string | undefined;
    readonly showHeader: boolean | undefined;
    readonly showSelectionLabel: boolean | undefined;
    readonly showTimeLevel: boolean | undefined;
    readonly showHorizontalScrollbar: boolean | undefined;
    /** 规范列出 0 年、1 季、2 月、3 日。保留其他无符号整数。 */
    readonly level: number;
    readonly selectionLevel: number;
    readonly scrollPosition: string | undefined;
    readonly style: string | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** 时间线缓存定义（[MS-XLSX] §2.1.7）。按文件顺序保留关联透视表。 @public */
export interface TimelineCacheDefinitionPart extends XmlPartModel {
    readonly name: string;
    readonly uid: string | undefined;
    readonly sourceName: string;
    readonly pivotTables: readonly { readonly tabId: number; readonly name: string }[];
    readonly state: TimelineState;
    readonly timelinePivotFilter: TimelinePivotFilter | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** 时间线缓存的显示范围、选区和刷新状态（§2.6.116）。 @public */
export interface TimelineState {
    readonly singleRangeFilterState: boolean | undefined;
    readonly minimalRefreshVersion: number;
    readonly lastRefreshVersion: number;
    readonly pivotCacheId: number;
    readonly filterType: PivotFilterType;
    readonly selection: TimelineRange | undefined;
    readonly bounds: TimelineRange;
    readonly extLst: readonly UnknownExtension[];
}

/** 时间线起止日期时间，保留时区与小数秒（§2.6.115）。 @public */
export interface TimelineRange {
    readonly startDate: string;
    readonly endDate: string;
}

/** 时间线缓存声明的透视筛选（§2.6.118）。 @public */
export interface TimelinePivotFilter {
    readonly useWholeDay: boolean | undefined;
    readonly fld: number;
    readonly id: number;
    readonly name: string | undefined;
    readonly description: string | undefined;
    readonly autoFilter: AutoFilter | undefined;
}
