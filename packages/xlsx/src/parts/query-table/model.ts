import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import type { SortState } from '../worksheet/auto-filter.js';

/**
 * 查询结果行数变化时的调整方式（§18.18.39）。
 * @public
 */
export type GrowShrinkType = 'insertDelete' | 'insertClear' | 'overwriteClear';

/**
 * 查询表的刷新设置和上次刷新时的字段信息（ECMA-376 Part 1 §18.12.2）。
 * @public
 */
export interface QueryTablePart extends XmlPartModel {
    readonly name: string;
    /** 修订标识（`xr16:uid`，按 `ST_Guid` 校验并去除首尾 XML 空白）。 */
    readonly uid: string | undefined;
    /** 只读取连接 ID，不加载连接或刷新数据。 */
    readonly connectionId: number;
    readonly growShrinkType: GrowShrinkType | undefined;
    readonly autoFormatId: number | undefined;
    readonly headers: boolean | undefined;
    readonly rowNumbers: boolean | undefined;
    readonly disableRefresh: boolean | undefined;
    readonly backgroundRefresh: boolean | undefined;
    readonly firstBackgroundRefresh: boolean | undefined;
    readonly refreshOnLoad: boolean | undefined;
    readonly fillFormulas: boolean | undefined;
    readonly removeDataOnSave: boolean | undefined;
    readonly disableEdit: boolean | undefined;
    readonly preserveFormatting: boolean | undefined;
    readonly adjustColumnWidth: boolean | undefined;
    readonly intermediate: boolean | undefined;
    readonly applyNumberFormats: boolean | undefined;
    readonly applyBorderFormats: boolean | undefined;
    readonly applyFontFormats: boolean | undefined;
    readonly applyPatternFormats: boolean | undefined;
    readonly applyAlignmentFormats: boolean | undefined;
    readonly applyWidthHeightFormats: boolean | undefined;
    readonly queryTableRefresh: QueryTableRefresh | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 查询表刷新信息（§18.12.6）。
 * @public
 */
export interface QueryTableRefresh {
    readonly preserveSortFilterLayout: boolean | undefined;
    readonly fieldIdWrapped: boolean | undefined;
    readonly headersInLastRefresh: boolean | undefined;
    readonly minimumVersion: number | undefined;
    readonly nextId: number | undefined;
    readonly unboundColumnsLeft: number | undefined;
    readonly unboundColumnsRight: number | undefined;
    readonly queryTableFields: QueryTableFields;
    readonly queryTableDeletedFields: QueryTableDeletedFields | undefined;
    readonly sortState: SortState | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 字段集合。声明的 count 与实际条数分开读取（§18.12.5）。
 * @public
 */
export interface QueryTableFields {
    readonly count: number | undefined;
    readonly fields: readonly QueryTableField[];
}

/**
 * 查询字段与关联的表列 ID（§18.12.4）。
 * @public
 */
export interface QueryTableField {
    readonly id: number;
    readonly name: string | undefined;
    readonly dataBound: boolean | undefined;
    readonly rowNumbers: boolean | undefined;
    readonly fillFormulas: boolean | undefined;
    readonly clipped: boolean | undefined;
    readonly tableColumnId: number | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 已删除字段集合（§18.12.3）。
 * @public
 */
export interface QueryTableDeletedFields {
    readonly count: number | undefined;
    readonly fields: readonly QueryTableDeletedField[];
}

/**
 * 已删除的查询字段（§18.12.1）。
 * @public
 */
export interface QueryTableDeletedField {
    readonly name: string;
}
