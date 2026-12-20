import type { UnknownExtension } from '../shared/ext-lst.js';
import type { PivotArea } from '../shared/pivot-area.js';

/**
 * 透视表字段（§18.10.1.69），按 pivotFields 中的原始位置排列。
 * @public
 */
export interface PivotField {
    readonly name: string | undefined;
    readonly subtotalCaption: string | undefined;
    readonly uniqueMemberProperty: string | undefined;
    readonly axis: 'axisRow' | 'axisCol' | 'axisPage' | 'axisValues' | undefined;
    readonly sortType: 'manual' | 'ascending' | 'descending' | undefined;
    readonly numFmtId: number | undefined;
    readonly itemPageCount: number | undefined;
    readonly rankBy: number | undefined;
    readonly dataField: boolean | undefined;
    readonly showDropDowns: boolean | undefined;
    readonly hiddenLevel: boolean | undefined;
    readonly compact: boolean | undefined;
    readonly allDrilled: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly subtotalTop: boolean | undefined;
    readonly dragToRow: boolean | undefined;
    readonly dragToCol: boolean | undefined;
    readonly multipleItemSelectionAllowed: boolean | undefined;
    readonly dragToPage: boolean | undefined;
    readonly dragToData: boolean | undefined;
    readonly dragOff: boolean | undefined;
    readonly showAll: boolean | undefined;
    readonly insertBlankRow: boolean | undefined;
    readonly serverField: boolean | undefined;
    readonly insertPageBreak: boolean | undefined;
    readonly autoShow: boolean | undefined;
    readonly topAutoShow: boolean | undefined;
    readonly hideNewItems: boolean | undefined;
    readonly measureFilter: boolean | undefined;
    readonly includeNewItemsInFilter: boolean | undefined;
    readonly dataSourceSort: boolean | undefined;
    readonly nonAutoSortDefault: boolean | undefined;
    readonly defaultSubtotal: boolean | undefined;
    readonly sumSubtotal: boolean | undefined;
    readonly countASubtotal: boolean | undefined;
    readonly avgSubtotal: boolean | undefined;
    readonly maxSubtotal: boolean | undefined;
    readonly minSubtotal: boolean | undefined;
    readonly productSubtotal: boolean | undefined;
    readonly countSubtotal: boolean | undefined;
    readonly stdDevSubtotal: boolean | undefined;
    readonly stdDevPSubtotal: boolean | undefined;
    readonly varSubtotal: boolean | undefined;
    readonly varPSubtotal: boolean | undefined;
    readonly showPropCell: boolean | undefined;
    readonly showPropTip: boolean | undefined;
    readonly showPropAsCaption: boolean | undefined;
    readonly defaultAttributeDrillState: boolean | undefined;
    readonly items:
        | { readonly count: number | undefined; readonly items: readonly PivotFieldItem[] }
        | undefined;
    /** 自动排序范围（§18.10.1.1），保留区域和原始引用，省略时为 undefined。 */
    readonly autoSortScope: { readonly pivotArea: PivotArea } | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 字段成员（§18.10.1.45）。x 为共享项索引。
 * @public
 */
export interface PivotFieldItem {
    readonly n: string | undefined;
    readonly t:
        | 'data'
        | 'default'
        | 'sum'
        | 'countA'
        | 'avg'
        | 'max'
        | 'min'
        | 'product'
        | 'count'
        | 'stdDev'
        | 'stdDevP'
        | 'var'
        | 'varP'
        | 'grand'
        | 'blank'
        | undefined;
    readonly h: boolean | undefined;
    readonly s: boolean | undefined;
    readonly sd: boolean | undefined;
    readonly f: boolean | undefined;
    readonly m: boolean | undefined;
    readonly c: boolean | undefined;
    readonly d: boolean | undefined;
    readonly e: boolean | undefined;
    readonly x: number | undefined;
}

/**
 * 行列轴项目（§18.10.1.44）。保留省略的 v 和声明的重复数 r。
 * @public
 */
export interface PivotAxisItem {
    readonly t: PivotFieldItem['t'];
    readonly r: number | undefined;
    readonly i: number | undefined;
    readonly x: readonly { readonly v: number | undefined }[];
}

/**
 * 报表筛选字段（§18.10.1.62）。
 * @public
 */
export interface PivotPageField {
    readonly fld: number;
    readonly hier: number | undefined;
    readonly item: number | undefined;
    readonly name: string | undefined;
    readonly cap: string | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 值字段（§18.10.1.22）。subtotal 表示聚合函数，showDataAs 表示显示方式。
 * @public
 */
export interface PivotDataField {
    readonly name: string | undefined;
    readonly fld: number;
    readonly baseItem: number | undefined;
    readonly numFmtId: number | undefined;
    readonly baseField: number | undefined;
    readonly subtotal:
        | 'average'
        | 'count'
        | 'countNums'
        | 'max'
        | 'min'
        | 'product'
        | 'stdDev'
        | 'stdDevp'
        | 'sum'
        | 'var'
        | 'varp'
        | undefined;
    readonly showDataAs:
        | 'normal'
        | 'difference'
        | 'percent'
        | 'percentDiff'
        | 'runTotal'
        | 'percentOfRow'
        | 'percentOfCol'
        | 'percentOfTotal'
        | 'index'
        | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 透视表样式声明（§18.10.1.74）。
 * @public
 */
export interface PivotTableStyleInfo {
    readonly name: string | undefined;
    readonly showRowHeaders: boolean | undefined;
    readonly showColHeaders: boolean | undefined;
    readonly showRowStripes: boolean | undefined;
    readonly showColStripes: boolean | undefined;
    readonly showLastColumn: boolean | undefined;
}
