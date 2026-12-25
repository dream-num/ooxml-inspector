import { drawingTextBodyToPlainText } from '@ooxml-inspector/drawingml';
import type {
    DrawingCoordinate,
    DrawingTable,
    DrawingTableCell,
    DrawingTableRow,
} from '@ooxml-inspector/drawingml';
import { type FTextHyperlink, collectTextHyperlinks } from './hyperlink.js';
import type { ObjectContext } from './objects.js';

/** 图形框中的 DrawingML 表格。 @public */
export class FTable {
    readonly rowCount: number;
    /** 表格网格声明的列数。 */
    readonly colCount: number;
    /** 仅取 tblPr.tableStyleId，不解析表格样式。 */
    readonly tableStyleId: string | undefined;

    readonly #context: ObjectContext;
    private cachedRows: readonly FTableRow[] | undefined;

    /** @internal */
    constructor(
        readonly partModel: DrawingTable,
        context: ObjectContext,
    ) {
        this.#context = context;
        this.rowCount = partModel.tr.length;
        this.colCount = partModel.tblGrid.length;
        this.tableStyleId = partModel.tblPr?.tableStyleId;
    }

    /** 按文档顺序返回直属行。 */
    rows(): readonly FTableRow[] {
        this.cachedRows ??= this.partModel.tr.map(
            (row, index) => new FTableRow(row, index, this.#context),
        );
        return this.cachedRows;
    }

    /**
     * 行列索引从 0 开始。colIndex 是该行 tc 数组中的位置，且须小于 colCount。
     * 索引非整数、越界或该行缺少对应单元格时返回 undefined。
     */
    cell(rowIndex: number, colIndex: number): FTableCell | undefined {
        if (!Number.isInteger(rowIndex) || rowIndex < 0 || rowIndex >= this.rowCount)
            return undefined;
        if (!Number.isInteger(colIndex) || colIndex < 0 || colIndex >= this.colCount)
            return undefined;
        return this.rows()[rowIndex]?.cells()[colIndex];
    }
}

/** 表格行，index 为从 0 开始的行索引。 @public */
export class FTableRow {
    /** 保留行高的 EMU 数值或带单位的原始量值。 */
    readonly height: DrawingCoordinate;

    readonly #context: ObjectContext;
    private cachedCells: readonly FTableCell[] | undefined;

    /** @internal */
    constructor(
        readonly partModel: DrawingTableRow,
        readonly index: number,
        context: ObjectContext,
    ) {
        this.#context = context;
        this.height = partModel.h;
    }

    /** 按文档顺序返回直属单元格，保留合并区域的延续格。 */
    cells(): readonly FTableCell[] {
        this.cachedCells ??= this.partModel.tc.map(
            (cell, colIndex) => new FTableCell(cell, this.index, colIndex, this.#context),
        );
        return this.cachedCells;
    }
}

/** 表格单元格，rowIndex 为从 0 开始的行索引，colIndex 为该行 tc 数组中从 0 开始的位置。 @public */
export class FTableCell {
    /** 跨列数，仅在省略时补 1，显式 0 或负值原样保留。 */
    readonly gridSpan: number;
    /** 跨行数，仅在省略时补 1，显式 0 或负值原样保留。 */
    readonly rowSpan: number;
    /** 是否为水平合并的延续格。 */
    readonly hMerge: boolean;
    /** 是否为垂直合并的延续格。 */
    readonly vMerge: boolean;

    readonly #context: ObjectContext;
    #cachedTextHyperlinks: readonly FTextHyperlink[] | undefined;

    /** @internal */
    constructor(
        readonly partModel: DrawingTableCell,
        readonly rowIndex: number,
        readonly colIndex: number,
        context: ObjectContext,
    ) {
        this.#context = context;
        this.gridSpan = partModel.gridSpan ?? 1;
        this.rowSpan = partModel.rowSpan ?? 1;
        this.hMerge = partModel.hMerge === true;
        this.vMerge = partModel.vMerge === true;
    }

    /** 返回当前单元格的纯文本，未声明 txBody 时返回 undefined。 */
    text(): string | undefined {
        const { txBody } = this.partModel;
        return txBody === undefined ? undefined : drawingTextBodyToPlainText(txBody);
    }

    /** 按片段顺序返回直接声明的文本链接，同一片段先点击后悬停。无链接时返回空数组。 */
    textHyperlinks(): readonly FTextHyperlink[] {
        this.#cachedTextHyperlinks ??= collectTextHyperlinks(this.partModel.txBody, this.#context);
        return this.#cachedTextHyperlinks;
    }
}
