import { formatCellRange, parseCellRef } from '../common/cell-ref.js';
import { XlsxError } from '../errors.js';
import type { CellValue } from './cell-value.js';
import type { FCell } from './cell.js';
import type { WorksheetFacadeHost } from './sheet-entities.js';
import type { FWorksheet } from './worksheet.js';

/**
 * 工作表内只读矩形区域句柄（1-based 闭区间），支持稠密矩阵读取与稀疏安全遍历。
 * @public
 */
export class FRange {
    private readonly host: WorksheetFacadeHost;

    /** 所属工作表门面。 */
    readonly worksheet: FWorksheet;
    /** 规范化大写区域引用（单格如 `'A1'`，多格如 `'A1:C3'`）。 */
    readonly ref: string;
    /** 1-based 起始行号。 */
    readonly startRow: number;
    /** 1-based 起始列号。 */
    readonly startCol: number;
    /** 1-based 结束行号。 */
    readonly endRow: number;
    /** 1-based 结束列号。 */
    readonly endCol: number;
    /** 区域行数。 */
    readonly rowCount: number;
    /** 区域列数。 */
    readonly colCount: number;

    /** @internal */
    constructor(
        host: WorksheetFacadeHost,
        startRow: number,
        startCol: number,
        endRow: number,
        endCol: number,
    ) {
        this.host = host;
        this.worksheet = host.worksheet;
        this.startRow = startRow;
        this.startCol = startCol;
        this.endRow = endRow;
        this.endCol = endCol;
        this.rowCount = endRow - startRow + 1;
        this.colCount = endCol - startCol + 1;
        this.ref = formatCellRange(startRow, startCol, endRow, endCol);
    }

    /** 按行优先读取区域内全部单元格的语义值二维矩阵（缺失格填 `null`）。 */
    values(): CellValue[][] {
        const matrix: CellValue[][] = [];
        for (let r = this.startRow; r <= this.endRow; r++) {
            const rowValues: CellValue[] = [];
            for (let c = this.startCol; c <= this.endCol; c++) {
                rowValues.push(this.host.createCell(r, c).value);
            }
            matrix.push(rowValues);
        }
        return matrix;
    }

    /** 按行优先读取区域内全部 `FCell` 句柄二维矩阵（缺失格返回 `exists === false` 的只读句柄）。 */
    cells(): FCell[][] {
        const matrix: FCell[][] = [];
        for (let r = this.startRow; r <= this.endRow; r++) {
            const rowCells: FCell[] = [];
            for (let c = this.startCol; c <= this.endCol; c++) {
                rowCells.push(this.host.createCell(r, c));
            }
            matrix.push(rowCells);
        }
        return matrix;
    }

    /** 稀疏遍历区域内真实存在于 XML `<sheetData>` 中的单元格（按文档顺序，不物化空格，大范围安全）。 */
    *iterCells(): IterableIterator<FCell> {
        for (const row of this.host.rawWorksheet.rows.values()) {
            if (row.row < this.startRow || row.row > this.endRow) {
                continue;
            }
            for (const cell of row.cells.values()) {
                if (cell.col < this.startCol || cell.col > this.endCol) {
                    continue;
                }
                yield this.host.createCell(cell.row, cell.col, cell.ref);
            }
        }
    }

    /** 按区域逐行流式产出 `FCell[]`（每行长度等于 `colCount`）。 */
    *iterRows(): IterableIterator<FCell[]> {
        for (let r = this.startRow; r <= this.endRow; r++) {
            const rowCells: FCell[] = [];
            for (let c = this.startCol; c <= this.endCol; c++) {
                rowCells.push(this.host.createCell(r, c));
            }
            yield rowCells;
        }
    }

    /** 按区域逐列流式产出 `FCell[]`（每列长度等于 `rowCount`）。 */
    *iterCols(): IterableIterator<FCell[]> {
        for (let c = this.startCol; c <= this.endCol; c++) {
            const colCells: FCell[] = [];
            for (let r = this.startRow; r <= this.endRow; r++) {
                colCells.push(this.host.createCell(r, c));
            }
            yield colCells;
        }
    }

    /** 判断指定 A1 坐标或 1-based `(row, col)` 是否落在本区域内（非法坐标抛 `XlsxError('INVALID_CELL_REF')`）。 */
    contains(ref: string): boolean;
    contains(row: number, col: number): boolean;
    contains(refOrRow: string | number, col?: number): boolean {
        if (typeof refOrRow === 'string') {
            const parsed = parseCellRef(refOrRow);
            if (parsed === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid cell reference ${JSON.stringify(refOrRow)} in ${this.host.path}`,
                    { path: this.host.path, cellRef: refOrRow },
                );
            }
            return (
                parsed.row >= this.startRow &&
                parsed.row <= this.endRow &&
                parsed.col >= this.startCol &&
                parsed.col <= this.endCol
            );
        }
        if (
            !Number.isSafeInteger(refOrRow) ||
            refOrRow < 1 ||
            col === undefined ||
            !Number.isSafeInteger(col) ||
            col < 1
        ) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid cell coordinates (${String(refOrRow)}, ${String(col)}) in ${this.host.path}`,
                { path: this.host.path },
            );
        }
        return (
            refOrRow >= this.startRow &&
            refOrRow <= this.endRow &&
            col >= this.startCol &&
            col <= this.endCol
        );
    }
}
