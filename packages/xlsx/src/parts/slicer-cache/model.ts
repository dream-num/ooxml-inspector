import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** 切片器缓存定义（[MS-XLSX] §2.6.70）。
 * @public
 */
export interface SlicerCacheDefinitionPart extends XmlPartModel {
    readonly name: string;
    readonly sourceName: string;
    readonly uid: string | undefined;
    readonly pivotTables: readonly SlicerCachePivotTable[];
    readonly data: TabularSlicerCache | OlapSlicerCache | undefined;
    readonly extLst: readonly SlicerCacheExtension[];
}

/** 关联的透视表。
 * @public
 */
export interface SlicerCachePivotTable {
    readonly tabId: number;
    readonly name: string;
}

/** 切片器交叉筛选方式。
 * @public
 */
export type SlicerCacheCrossFilter = 'none' | 'showItemsWithDataAtTop' | 'showItemsWithNoData';

/** 透视表与普通表格切片器缓存共用的排序和交叉筛选属性。
 * @public
 */
export interface SlicerCacheSortOptions {
    readonly sortOrder: 'ascending' | 'descending' | undefined;
    readonly customListSort: boolean | undefined;
    readonly crossFilter: SlicerCacheCrossFilter | undefined;
}

/** 非 OLAP 透视表的切片器缓存。
 * @public
 */
export interface TabularSlicerCache extends SlicerCacheSortOptions {
    readonly type: 'tabular';
    readonly pivotCacheId: number;
    readonly showMissing: boolean | undefined;
    readonly items:
        | {
              readonly count: number | undefined;
              /** x 为缓存字段中的项索引，s 表示选中，nd 保留无数据标记，独立于 crossFilter。 */
              readonly i: readonly {
                  readonly x: number;
                  readonly s: boolean | undefined;
                  readonly nd: boolean | undefined;
              }[];
          }
        | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** 表格切片器源。column 保存 tableColumn 的 id。
 * @public
 */
export interface TableSlicerCacheExtension extends SlicerCacheSortOptions {
    readonly type: 'tableSlicerCache';
    readonly uri: string;
    readonly tableId: number;
    readonly column: number;
    readonly extLst: readonly UnknownExtension[];
}

/** OLAP 切片器的成员引用。p 从直接父成员开始，按原序列出祖先。 @public */
export interface OlapSlicerCacheMember {
    readonly n: string;
    readonly p: readonly { readonly n: string }[];
}

/** 一个范围内的缓存成员。c 为标题，nd 保留无数据标记，独立于层级的 crossFilter。 @public */
export interface OlapSlicerCacheItem extends OlapSlicerCacheMember {
    readonly c: string | undefined;
    readonly nd: boolean | undefined;
}

/** 缓存的 OLAP 层级。count 为层级成员总数，文件可以只缓存部分范围。 @public */
export interface OlapSlicerCacheLevel {
    readonly uniqueName: string;
    readonly sourceCaption: string | undefined;
    readonly count: number;
    readonly sortOrder: 'natural' | 'ascending' | 'descending' | undefined;
    readonly crossFilter: SlicerCacheCrossFilter | undefined;
    readonly ranges:
        | readonly {
              readonly startItem: number;
              readonly i: readonly OlapSlicerCacheItem[];
          }[]
        | undefined;
}

/**
 * OLAP 切片器缓存（[MS-XLSX] §2.6.80）。层级与选中项单独保留。
 * 若必需的容器只有替代分支而无直接声明，对应字段为 undefined，分支见部件 XML Tree。
 * @public
 */
export interface OlapSlicerCache {
    readonly type: 'olap';
    readonly pivotCacheId: number;
    readonly levels:
        | { readonly count: number | undefined; readonly items: readonly OlapSlicerCacheLevel[] }
        | undefined;
    readonly selections:
        | { readonly count: number | undefined; readonly items: readonly OlapSlicerCacheMember[] }
        | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** x15 附加透视表引用。独立于根下的 pivotTables，不查找关联目标。 @public */
export interface SlicerCachePivotTablesExtension {
    readonly type: 'slicerCachePivotTables';
    readonly uri: string;
    readonly pivotTables: readonly SlicerCachePivotTable[];
}

/** x15 隐藏无数据项的声明。根计数为层级数，层级的计数为隐藏项数。 @public */
export interface SlicerCacheHideItemsWithNoDataExtension {
    readonly type: 'slicerCacheHideItemsWithNoData';
    readonly uri: string;
    readonly count: number | undefined;
    readonly items: readonly { readonly uniqueName: string; readonly count: number }[];
}

/** 缓存根节点扩展。
 * @public
 */
export type SlicerCacheExtension =
    | UnknownExtension
    | TableSlicerCacheExtension
    | SlicerCachePivotTablesExtension
    | SlicerCacheHideItemsWithNoDataExtension;
