import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import type { Dxf } from '../styles/dxfs.js';
import type { FilterColumn, SortBy, SortMethod } from '../worksheet/auto-filter.js';
import type { X14IconSetType } from '../worksheet/x14-conditional-formatting.js';

/** 工作表隐式关系指向的命名视图集合（[MS-XLSX] §2.1.19）。 @public */
export interface NamedSheetViewsPart extends XmlPartModel {
    readonly namedSheetViews: readonly NamedSheetView[];
    readonly extLst: readonly UnknownExtension[];
}

/** 命名工作表视图，独立于工作表内的 customSheetViews（§2.6.210）。 @public */
export interface NamedSheetView {
    readonly name: string;
    readonly id: string;
    readonly nsvFilters: readonly NsvFilter[];
    readonly extLst: readonly UnknownExtension[];
}

/** 对单个 AutoFilter 声明的筛选和排序规则（§2.6.212）。 @public */
export interface NsvFilter {
    readonly filterId: string;
    /** 文件中的 ST_Ref 原文。 */
    readonly ref: string | undefined;
    readonly tableId: number | undefined;
    readonly columnFilters: readonly NsvColumnFilter[];
    readonly sortRules: NsvSortRules | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** 命名视图中的列筛选，外层列号与各条件的 colId 分别保留（§2.6.209）。 @public */
export interface NsvColumnFilter {
    readonly colId: number;
    readonly id: string | undefined;
    readonly dxf: Dxf | undefined;
    readonly filters: readonly FilterColumn[];
    readonly extLst: readonly UnknownExtension[];
}

/** 命名工作表视图声明的排序规则及排序选项（§2.6.214）。 @public */
export interface NsvSortRules {
    readonly sortMethod: SortMethod | undefined;
    readonly caseSensitive: boolean | undefined;
    readonly rules: readonly NsvSortRule[];
    readonly extLst: readonly UnknownExtension[];
}

/** 单列排序规则，可省略整个排序条件（§2.6.213）。 @public */
export interface NsvSortRule {
    readonly colId: number;
    readonly id: string | undefined;
    readonly dxf: Dxf | undefined;
    readonly condition: NsvSortCondition | undefined;
}

/** 命名视图的普通排序和富值排序。两者共用 x14 排序属性（§2.6.61、§2.6.169）。 @public */
export type NsvSortCondition = {
    readonly ref: string;
    readonly descending: boolean | undefined;
    readonly sortBy: SortBy | undefined;
    readonly customList: string | undefined;
    readonly dxfId: number | undefined;
    readonly iconSet: X14IconSetType | undefined;
    readonly iconId: number | undefined;
} & (
    | { readonly type: 'sortCondition' }
    | { readonly type: 'richSortCondition'; readonly richSortKey: string | undefined }
);
