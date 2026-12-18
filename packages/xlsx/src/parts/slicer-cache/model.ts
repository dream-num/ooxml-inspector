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
    // OLAP 仅标记来源，成员与层级可通过 xmlDocument() 查询。
    readonly data: TabularSlicerCache | { readonly type: 'olap' } | undefined;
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
              /** x 为缓存字段中的项索引，s 表示选中，nd 表示交叉筛选后无数据。 */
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

/** 缓存根节点扩展。
 * @public
 */
export type SlicerCacheExtension = UnknownExtension | TableSlicerCacheExtension;
