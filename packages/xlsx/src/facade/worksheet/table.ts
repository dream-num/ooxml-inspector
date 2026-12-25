import { parseCellRange } from '../../common/cell-ref.js';
import { XlsxError } from '../../errors.js';
import type { Connection, ConnectionsPart } from '../../parts/connections/model.js';
import type { QueryTablePart } from '../../parts/query-table/model.js';
import type {
    TableColumn,
    TablePart,
    TableType,
    TotalsRowFunction,
} from '../../parts/table/index.js';
import { normalizeName } from '../shared/name-match.js';
import type { WorksheetFacadeHost } from './entities.js';
import type { FWorksheet } from './index.js';
import { FRange } from './range.js';

/** 工作簿与工作表按相同规则索引两个名称，冲突时保留首次命中。 */
export function indexTableNames(tables: readonly FTable[]): ReadonlyMap<string, FTable> {
    const byName = new Map<string, FTable>();
    for (const table of tables) {
        for (const name of [table.displayName, table.name]) {
            if (name === undefined) continue;
            const key = normalizeName(name);
            if (!byName.has(key)) byName.set(key, table);
        }
    }
    return byName;
}

/**
 * 工作表表格。构造时校验行数、汇总行声明和实际列数，冲突时抛出 INVALID_TABLE。
 * 原始声明可独立通过工作表的 `parts.tables()` 读取。
 * @public
 */
export class FTable {
    readonly worksheet: FWorksheet;
    readonly id: number;
    readonly name: string | undefined;
    readonly displayName: string;
    /** 省略时为 worksheet。 */
    readonly tableType: TableType;
    /** 省略时为 1。 */
    readonly headerRowCount: number;
    /** 省略时为 0，独立于汇总行显示历史。 */
    readonly totalsRowCount: number;
    /** 包含表头与汇总行的完整区域。 */
    readonly range: FRange;
    readonly headerRange: FRange | undefined;
    /** 表头和汇总行之间的数据区，无数据行时为 undefined。 */
    readonly dataRange: FRange | undefined;
    readonly totalsRange: FRange | undefined;
    private cachedColumns: readonly FTableColumn[] | undefined;

    /** @internal */
    constructor(
        private readonly host: WorksheetFacadeHost,
        readonly partModel: TablePart,
        private readonly loadQueryTable: () => QueryTablePart | undefined,
        private readonly getConnections: () => ConnectionsPart | undefined,
    ) {
        this.worksheet = host.worksheet;
        this.id = partModel.id;
        this.name = partModel.name;
        this.displayName = partModel.displayName;
        this.tableType = partModel.tableType ?? 'worksheet';
        this.headerRowCount = partModel.headerRowCount ?? 1;
        this.totalsRowCount = partModel.totalsRowCount ?? 0;

        const { path, ref, tableColumns } = partModel;
        const bounds = parseCellRange(ref);
        if (!bounds) {
            throw new XlsxError('INVALID_CELL_REF', `Invalid table ref ${ref} in ${path}`, {
                path,
                cellRef: ref,
            });
        }
        const { startRow, startCol, endRow, endCol } = bounds;
        this.range = new FRange(host, startRow, startCol, endRow, endCol);
        const { headerRowCount, totalsRowCount } = this;
        if (
            headerRowCount > 1 ||
            totalsRowCount > 1 ||
            headerRowCount + totalsRowCount > this.range.rowCount
        ) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Invalid headerRowCount ${headerRowCount} and totalsRowCount ${totalsRowCount} for ${ref} in ${path}`,
                { path },
            );
        }
        if (totalsRowCount === 1 && partModel.totalsRowShown === false) {
            throw new XlsxError(
                'INVALID_TABLE',
                `totalsRowCount=1 conflicts with totalsRowShown=false in ${path}`,
                { path },
            );
        }
        if (tableColumns.length !== this.range.colCount) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Expected ${this.range.colCount} table columns for ${ref} in ${path}, got ${tableColumns.length}`,
                { path },
            );
        }

        const firstDataRow = startRow + headerRowCount;
        const lastDataRow = endRow - totalsRowCount;
        if (headerRowCount > 0)
            this.headerRange = new FRange(host, startRow, startCol, firstDataRow - 1, endCol);
        if (firstDataRow <= lastDataRow)
            this.dataRange = new FRange(host, firstDataRow, startCol, lastDataRow, endCol);
        if (totalsRowCount > 0)
            this.totalsRange = new FRange(host, lastDataRow + 1, startCol, endRow, endCol);
    }

    /** 按 tableColumns 声明顺序返回并缓存各列。 */
    columns(): readonly FTableColumn[] {
        this.cachedColumns ??= this.partModel.tableColumns.map(
            (column, index) => new FTableColumn(this.host, this, index, column),
        );
        return this.cachedColumns;
    }

    /** 忽略大小写查找首个同名列。 */
    column(name: string): FTableColumn | undefined {
        const key = normalizeName(name);
        return this.columns().find((column) => normalizeName(column.name) === key);
    }

    /** 仅沿本表格的 queryTable 关系加载。无关系时返回 undefined，关系或声明非法时抛出 INVALID_QUERY_TABLE。 */
    queryTable(): QueryTablePart | undefined {
        return this.loadQueryTable();
    }

    /** 按表格声明的 connectionId 查找工作簿连接，未声明或未命中时返回 undefined。 */
    connection(): Connection | undefined {
        const { connectionId } = this.partModel;
        if (connectionId === undefined) return undefined;
        return this.getConnections()?.connections.find((entry) => entry.id === connectionId);
    }
}

/**
 * 表格列。各区域取所属表格对应区域中的单列，缺失区域保持 undefined。
 * @public
 */
export class FTableColumn {
    readonly id: number;
    readonly name: string;
    /** 省略时为 none。 */
    readonly totalsRowFunction: TotalsRowFunction;
    readonly totalsRowLabel: string | undefined;
    readonly range: FRange;
    readonly headerRange: FRange | undefined;
    readonly dataRange: FRange | undefined;
    readonly totalsRange: FRange | undefined;

    /** @internal */
    constructor(
        host: WorksheetFacadeHost,
        readonly table: FTable,
        /** 在 tableColumns 中从 0 开始的位置，与列 ID 无关。 */
        readonly index: number,
        readonly partModel: TableColumn,
    ) {
        this.id = partModel.id;
        this.name = partModel.name;
        this.totalsRowFunction = partModel.totalsRowFunction ?? 'none';
        this.totalsRowLabel = partModel.totalsRowLabel;
        const col = table.range.startCol + index;
        const slice = (range: FRange) => new FRange(host, range.startRow, col, range.endRow, col);
        this.range = slice(table.range);
        this.headerRange = table.headerRange && slice(table.headerRange);
        this.dataRange = table.dataRange && slice(table.dataRange);
        this.totalsRange = table.totalsRange && slice(table.totalsRange);
    }
}
