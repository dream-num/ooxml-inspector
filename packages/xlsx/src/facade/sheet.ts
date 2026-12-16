import type { ChartPart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import { parseCellRef } from '../common/cell-ref.js';
import { isOfficeRelType } from '../common/namespace.js';
import { XlsxError } from '../errors.js';
import { parseCommentsPart } from '../parts/comments/index.js';
import type { CommentsPart } from '../parts/comments/index.js';
import { parseDrawingPart } from '../parts/drawing/index.js';
import type { DrawingPart } from '../parts/drawing/index.js';
import { parseTablePart } from '../parts/table/index.js';
import type { TablePart } from '../parts/table/index.js';
import {
    THREADED_COMMENT_REL_TYPE,
    parseThreadedCommentsPart,
} from '../parts/threaded-comments/index.js';
import type { ThreadedCommentsPart } from '../parts/threaded-comments/index.js';
import type { SheetState } from '../parts/workbook/index.js';
import { parseWorksheetPart } from '../parts/worksheet/index.js';
import type {
    Cell,
    Col,
    MergeCell,
    Row,
    SheetDimension,
    SheetFormatPr,
    WorksheetPart,
} from '../parts/worksheet/index.js';
import { resolveCellValue } from './cell-value.js';
import type { ResolvedCellValue } from './cell-value.js';

/**
 * 电子表格中的单张普通工作表高层门面；内部封装忠实 Part Model `WorksheetPart`。
 * @public
 */
export class Sheet {
    private readonly getSharedStrings: () => readonly string[];
    private readonly getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[];
    private cachedTableParts: readonly TablePart[] | undefined;
    private commentsLoaded = false;
    private cachedCommentsPart: CommentsPart | undefined;
    private threadedCommentsLoaded = false;
    private cachedThreadedCommentsPart: ThreadedCommentsPart | undefined;
    private drawingLoaded = false;
    private cachedDrawingPart: DrawingPart | undefined;
    private cachedChartParts: readonly ChartPart[] | undefined;

    /** 工作表标签名（`<sheet name="...">`）。 */
    readonly name: string;
    /** 工作簿内唯一数字标识（`<sheet sheetId="...">`）。 */
    readonly sheetId: number;
    /** 规范默认可见状态（`<sheet state>` 省略时默认为 `'visible'`）。 */
    readonly state: SheetState;
    /** 对应工作表 Part 的规范化 OPC 路径（如 `'/xl/worksheets/sheet1.xml'`）。 */
    readonly path: string;
    /** 底层 OPC `Part`。 */
    readonly rawPart: Part;
    /** 对应的忠实工作表 Part Model。 */
    readonly part: WorksheetPart;
    /** 工作表 XML 声明的使用范围（`<dimension>`，省略时为 `undefined`）。 */
    readonly dimension: SheetDimension | undefined;
    /** 工作表全局默认布局属性（`<sheetFormatPr>`，省略时为 `undefined`）。 */
    readonly sheetFormatPr: SheetFormatPr | undefined;
    /** 工作表列定义列表（汇总全部 `<cols>` 块内的 `<col>`，按文档顺序排列）。 */
    readonly cols: readonly Col[];
    /** 工作表稀疏行映射（按 1-based 行号索引，保留文档顺序，含不含单元格的空行）。 */
    readonly rows: ReadonlyMap<number, Row>;
    /** 工作表合并单元格列表（`<mergeCells>`，按文档顺序排列）。 */
    readonly mergeCells: readonly MergeCell[];

    /** @internal */
    constructor(
        name: string,
        sheetId: number,
        state: SheetState,
        rawPart: Part,
        getSharedStrings: () => readonly string[],
        getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[],
    ) {
        const part = parseWorksheetPart(rawPart);
        this.name = name;
        this.sheetId = sheetId;
        this.state = state;
        this.path = part.path;
        this.rawPart = rawPart;
        this.part = part;
        this.dimension = part.dimension;
        this.sheetFormatPr = part.sheetFormatPr;
        this.cols = part.cols;
        this.rows = part.rows;
        this.mergeCells = part.mergeCells;
        this.getSharedStrings = getSharedStrings;
        this.getDrawingChartParts = getDrawingChartParts;
    }

    /** 首次调用时按需解析并缓存工作表底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.part.xmlDocument();
    }

    /** 按 `<tableParts>` 顺序按需流式解析并缓存当前工作表关联的全部 `TablePart`。 */
    tableParts(): readonly TablePart[] {
        if (this.cachedTableParts !== undefined) {
            return this.cachedTableParts;
        }
        const tables: TablePart[] = [];
        for (const ref of this.part.tableParts) {
            const rel = this.rawPart.relationship(ref.rId);
            if (rel === undefined || !isOfficeRelType(rel.type, 'table')) {
                throw new XlsxError(
                    'INVALID_TABLE',
                    `Table relationship ${JSON.stringify(ref.rId)} not found or has unexpected type in ${this.path}`,
                    { path: this.path },
                );
            }
            const target = this.rawPart.resolveRel(ref.rId);
            if (target === undefined) {
                const targetPath = this.rawPart.resolveRelTarget(ref.rId);
                throw new XlsxError(
                    'INVALID_TABLE',
                    `Target part for table relationship ${JSON.stringify(ref.rId)} (${targetPath ?? rel.target}) is missing`,
                    { path: targetPath ?? this.path },
                );
            }
            tables.push(parseTablePart(target));
        }
        this.cachedTableParts = tables;
        return tables;
    }

    /** 按需流式解析并缓存当前工作表关联的 `comments*.xml`（无 `comments` 关系时返回 `undefined`）。 */
    commentsPart(): CommentsPart | undefined {
        if (this.commentsLoaded) {
            return this.cachedCommentsPart;
        }
        const commentRels = this.rawPart
            .relationships()
            .filter((rel) => isOfficeRelType(rel.type, 'comments'));
        const [commentRel] = commentRels;
        if (commentRel === undefined) {
            this.commentsLoaded = true;
            return undefined;
        }
        if (commentRels.length > 1) {
            throw new XlsxError(
                'INVALID_COMMENTS',
                `Worksheet ${this.path} contains multiple (${commentRels.length}) comments relationships`,
                { path: this.path },
            );
        }
        const target = this.rawPart.resolveRel(commentRel.id);
        if (target === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(commentRel.id);
            throw new XlsxError(
                'INVALID_COMMENTS',
                `Target part for comments relationship ${JSON.stringify(commentRel.id)} (${targetPath ?? commentRel.target}) is missing`,
                { path: targetPath ?? this.path },
            );
        }
        const parsed = parseCommentsPart(target);
        this.cachedCommentsPart = parsed;
        this.commentsLoaded = true;
        return parsed;
    }

    /** 按需流式解析并缓存当前工作表关联的 `threadedComments/threadedComment*.xml`（无 `threadedComment` 关系时返回 `undefined`）。 */
    threadedCommentsPart(): ThreadedCommentsPart | undefined {
        if (this.threadedCommentsLoaded) {
            return this.cachedThreadedCommentsPart;
        }
        const rels = this.rawPart
            .relationships()
            .filter((rel) => rel.type === THREADED_COMMENT_REL_TYPE);
        const [rel] = rels;
        if (rel === undefined) {
            this.threadedCommentsLoaded = true;
            return undefined;
        }
        if (rels.length > 1) {
            throw new XlsxError(
                'INVALID_THREADED_COMMENTS',
                `Worksheet ${this.path} contains multiple (${rels.length}) threadedComment relationships`,
                { path: this.path },
            );
        }
        const target = this.rawPart.resolveRel(rel.id);
        if (target === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(rel.id);
            throw new XlsxError(
                'INVALID_THREADED_COMMENTS',
                `Target part for threadedComment relationship ${JSON.stringify(rel.id)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? this.path },
            );
        }
        const parsed = parseThreadedCommentsPart(target);
        this.cachedThreadedCommentsPart = parsed;
        this.threadedCommentsLoaded = true;
        return parsed;
    }

    /** 按需流式解析并缓存当前工作表关联的绘图 Part（`xl/drawings/drawing*.xml`；无 `<drawing>` 引用时返回 `undefined`）。 */
    drawingPart(): DrawingPart | undefined {
        if (this.drawingLoaded) {
            return this.cachedDrawingPart;
        }
        const ref = this.part.drawing;
        if (ref === undefined) {
            this.drawingLoaded = true;
            return undefined;
        }
        const rel = this.rawPart.relationship(ref.rId);
        if (rel === undefined || !isOfficeRelType(rel.type, 'drawing')) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Drawing relationship ${JSON.stringify(ref.rId)} not found or has unexpected type in ${this.path}`,
                { path: this.path },
            );
        }
        const target = this.rawPart.resolveRel(ref.rId);
        if (target === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(ref.rId);
            throw new XlsxError(
                'INVALID_DRAWING',
                `Target part for drawing relationship ${JSON.stringify(ref.rId)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? this.path },
            );
        }
        const parsed = parseDrawingPart(target);
        this.cachedDrawingPart = parsed;
        this.drawingLoaded = true;
        return parsed;
    }

    /** 按锚点顺序按需流式解析并缓存当前工作表绘图内引用的全部图表 Part（`xl/charts/chart*.xml`；无绘图或无图表时返回空数组）。 */
    chartParts(): readonly ChartPart[] {
        if (this.cachedChartParts !== undefined) {
            return this.cachedChartParts;
        }
        const drawing = this.drawingPart();
        const charts = drawing !== undefined ? this.getDrawingChartParts(drawing) : [];
        this.cachedChartParts = charts;
        return charts;
    }

    /** 按 1-based 列号查找首个覆盖该列的 `<col>` 定义。 */
    col(colIndex: number): Col | undefined {
        if (!Number.isSafeInteger(colIndex) || colIndex < 1) {
            return undefined;
        }
        return this.cols.find((c) => c.min <= colIndex && colIndex <= c.max);
    }

    /** 按 1-based 行号查找 `<row>` 对象。 */
    row(rowNumber: number): Row | undefined {
        if (!Number.isSafeInteger(rowNumber) || rowNumber < 1) {
            return undefined;
        }
        return this.rows.get(rowNumber);
    }

    /** 按 A1 坐标查找单个稀疏 `Cell`（列字母 ASCII 大小写不敏感）。 */
    cell(ref: string): Cell | undefined {
        const parsed = parseCellRef(ref);
        if (parsed === undefined) {
            return undefined;
        }
        return this.rows.get(parsed.row)?.cells.get(parsed.col);
    }

    /** 按 1-based `(row, col)` 查找单个稀疏 `Cell`。 */
    cellAt(row: number, col: number): Cell | undefined {
        if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col) || row < 1 || col < 1) {
            return undefined;
        }
        return this.rows.get(row)?.cells.get(col);
    }

    /** 按文档顺序零分配遍历工作表内全部稀疏单元格。 */
    forEachCell(fn: (cell: Cell) => void): void {
        for (const row of this.rows.values()) {
            for (const cell of row.cells.values()) {
                fn(cell);
            }
        }
    }

    /** 按 A1 坐标解析单元格语义值（单元格不存在时返回 `undefined`）。 */
    cellValue(ref: string): ResolvedCellValue | undefined {
        const c = this.cell(ref);
        return c !== undefined ? this.resolveCell(c) : undefined;
    }

    /** 按 1-based `(row, col)` 解析单元格语义值（单元格不存在时返回 `undefined`）。 */
    cellValueAt(row: number, col: number): ResolvedCellValue | undefined {
        const c = this.cellAt(row, col);
        return c !== undefined ? this.resolveCell(c) : undefined;
    }

    private resolveCell(cell: Cell): ResolvedCellValue {
        const needsSharedStrings =
            cell.t === 's' && cell.v !== undefined && cell.v.trim().length > 0;
        return resolveCellValue(
            cell,
            needsSharedStrings ? this.getSharedStrings() : undefined,
            this.path,
        );
    }
}
