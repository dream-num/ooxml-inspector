import type { ChartPart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import {
    formatCellRef,
    parseCellRange,
    parseCellRef,
    parseColRef,
    parseSqref,
    rangeContains,
} from '../common/cell-ref.js';
import type { CellRange } from '../common/cell-ref.js';
import { isOfficeRelType } from '../common/namespace.js';
import { parseUnsignedInt } from '../common/xml-attr.js';
import { XlsxError } from '../errors.js';
import { parseCommentsPart } from '../parts/comments/index.js';
import type { CommentsPart } from '../parts/comments/index.js';
import type { DrawingPart } from '../parts/drawing/index.js';
import type { Person } from '../parts/persons/index.js';
import type { SharedStringsPart } from '../parts/shared-strings/index.js';
import { richTextToPlainText } from '../parts/shared/rich-text.js';
import type { RichText } from '../parts/shared/rich-text.js';
import { parseTablePart } from '../parts/table/index.js';
import type { TablePart } from '../parts/table/index.js';
import {
    THREADED_COMMENT_REL_TYPE,
    parseThreadedCommentsPart,
} from '../parts/threaded-comments/index.js';
import type { ThreadedCommentsPart } from '../parts/threaded-comments/index.js';
import type { SheetState } from '../parts/workbook/index.js';
import type {
    Cell,
    Col,
    ConditionalFormatting,
    DataValidation,
    Row,
    WorksheetPart,
} from '../parts/worksheet/index.js';
import { resolveCellValue } from './cell-value.js';
import type { ResolvedCellValue } from './cell-value.js';
import { FCell } from './cell.js';
import { createLazySingleRelPart } from './lazy-rel-part.js';
import { FRange } from './range.js';
import type {
    FComment,
    FHyperlink,
    FThreadedComment,
    WorksheetFacadeHost,
    WorksheetParts,
} from './sheet-entities.js';

interface IndexedRange<T> {
    readonly range: CellRange;
    readonly item: T;
}

interface IndexedSqref<T> {
    readonly ranges: readonly CellRange[];
    readonly item: T;
}

/**
 * 电子表格中的单张普通工作表高层门面；通过 `ws.parts` 统一暴露 1:1 OOXML Part Model，
 * 顶层聚焦坐标/区域定位、稀疏遍历与跨 Part 语义反查。
 * @public
 */
export class FWorksheet {
    private readonly rawWorksheet: WorksheetPart;
    private readonly host: WorksheetFacadeHost;
    private readonly getSharedStrings: () => readonly string[];
    private readonly getSharedStringsPart: () => SharedStringsPart | undefined;
    private readonly getPerson: (id: string) => Person | undefined;
    private readonly resolveDrawing: (ownerRawPart: Part, rId: string) => DrawingPart;
    private readonly getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[];
    private readonly loadComments: () => CommentsPart | undefined;
    private readonly loadThreadedComments: () => ThreadedCommentsPart | undefined;

    private cachedTableParts: readonly TablePart[] | undefined;
    private cachedTableByLowerName: ReadonlyMap<string, TablePart> | undefined;
    private cachedIndexedTables: readonly IndexedRange<TablePart>[] | undefined;
    private drawingLoaded = false;
    private cachedDrawingPart: DrawingPart | undefined;
    private cachedChartParts: readonly ChartPart[] | undefined;

    private dimensionLoaded = false;
    private cachedDimension: FRange | undefined;
    private usedRangeLoaded = false;
    private cachedUsedRange: FRange | undefined;
    private cachedMergedRanges: readonly FRange[] | undefined;
    private cachedHyperlinks: readonly FHyperlink[] | undefined;
    private cachedIndexedHyperlinks: readonly IndexedRange<FHyperlink>[] | undefined;
    private cachedComments: readonly FComment[] | undefined;
    private cachedCommentsByCellKey: ReadonlyMap<string, FComment> | undefined;
    private cachedThreadedComments: readonly FThreadedComment[] | undefined;
    private cachedThreadedByCellKey: ReadonlyMap<string, readonly FThreadedComment[]> | undefined;
    private cachedIndexedThreadedComments: readonly IndexedRange<FThreadedComment>[] | undefined;
    private cachedIndexedDataValidations: readonly IndexedSqref<DataValidation>[] | undefined;
    private cachedIndexedConditionalFormattings:
        | readonly IndexedSqref<ConditionalFormatting>[]
        | undefined;

    /** 页签类型判别字面量（与 `FChartsheet` 构成判别联合 `FSheet`）。 */
    readonly kind = 'worksheet' as const;
    /** 在 `workbook.xml` `<sheets>` 中的 0-based 原始位置（与 `activeTab`、`localSheetId` 同坐标系）。 */
    readonly tabIndex: number;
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
    /** 工作表及关联子 Part 的 1:1 OOXML Part Model 统一入口。 */
    readonly parts: WorksheetParts;

    /** @internal */
    constructor(
        tabIndex: number,
        name: string,
        sheetId: number,
        state: SheetState,
        part: WorksheetPart,
        getSharedStrings: () => readonly string[],
        getSharedStringsPart: () => SharedStringsPart | undefined,
        getPerson: (id: string) => Person | undefined,
        resolveDrawing: (ownerRawPart: Part, rId: string) => DrawingPart,
        getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[],
    ) {
        this.tabIndex = tabIndex;
        this.name = name;
        this.sheetId = sheetId;
        this.state = state;
        this.path = part.path;
        this.rawPart = part.rawPart;
        this.rawWorksheet = part;
        this.getSharedStrings = getSharedStrings;
        this.getSharedStringsPart = getSharedStringsPart;
        this.getPerson = getPerson;
        this.resolveDrawing = resolveDrawing;
        this.getDrawingChartParts = getDrawingChartParts;

        this.loadComments = createLazySingleRelPart({
            source: part.rawPart,
            ownerLabel: `Worksheet ${part.path}`,
            relLabel: 'comments',
            match: (rel) => isOfficeRelType(rel.type, 'comments'),
            parse: parseCommentsPart,
            errorCode: 'INVALID_COMMENTS',
        });
        this.loadThreadedComments = createLazySingleRelPart({
            source: part.rawPart,
            ownerLabel: `Worksheet ${part.path}`,
            relLabel: 'threadedComment',
            match: (rel) => rel.type === THREADED_COMMENT_REL_TYPE,
            parse: parseThreadedCommentsPart,
            errorCode: 'INVALID_THREADED_COMMENTS',
        });

        this.parts = {
            worksheet: part,
            tables: () => this.loadTableParts(),
            comments: () => this.loadComments(),
            threadedComments: () => this.loadThreadedComments(),
            drawing: () => this.loadDrawingPart(),
            charts: () => this.loadChartParts(),
        };

        this.host = {
            worksheet: this,
            path: this.path,
            rawWorksheet: this.rawWorksheet,
            createCell: (row, col, ref) => this.buildCellHandle(row, col, ref),
            resolveCellValue: (cell) => this.resolveCell(cell),
            resolveCellRichText: (cell) => this.resolveRichText(cell),
            findMergedRange: (row, col) => this.findMergedRangeAt(row, col),
            findHyperlink: (row, col) => this.findHyperlinkAt(row, col),
            findComment: (row, col) => this.findCommentAt(row, col),
            findThreadedComments: (row, col) => this.findThreadedCommentsAt(row, col),
            findTable: (row, col) => this.findTableAt(row, col),
            findDataValidations: (row, col) => this.findDataValidationsAt(row, col),
            findConditionalFormattings: (row, col) => this.findConditionalFormattingsAt(row, col),
        };
    }

    // ------------------------------------------------------------------
    // 范围与合并区域
    // ------------------------------------------------------------------

    /** 工作表 XML `<dimension ref="..."/>` 声明的范围（省略时为 `undefined`）。 */
    dimension(): FRange | undefined {
        if (!this.dimensionLoaded) {
            const dim = this.rawWorksheet.dimension;
            this.cachedDimension =
                dim !== undefined
                    ? new FRange(this.host, dim.startRow, dim.startCol, dim.endRow, dim.endCol)
                    : undefined;
            this.dimensionLoaded = true;
        }
        return this.cachedDimension;
    }

    /** 按 `<sheetData>` 中实际存在的 `<c>` 计算出的最小外接矩形（空表时返回 `undefined`）。 */
    usedRange(): FRange | undefined {
        if (!this.usedRangeLoaded) {
            let minRow = Number.POSITIVE_INFINITY;
            let maxRow = 0;
            let minCol = Number.POSITIVE_INFINITY;
            let maxCol = 0;
            for (const row of this.rawWorksheet.rows.values()) {
                for (const cell of row.cells.values()) {
                    if (cell.row < minRow) minRow = cell.row;
                    if (cell.row > maxRow) maxRow = cell.row;
                    if (cell.col < minCol) minCol = cell.col;
                    if (cell.col > maxCol) maxCol = cell.col;
                }
            }
            this.cachedUsedRange =
                maxRow > 0 ? new FRange(this.host, minRow, minCol, maxRow, maxCol) : undefined;
            this.usedRangeLoaded = true;
        }
        return this.cachedUsedRange;
    }

    /** 返回全部 `<mergeCells>` 包装后的只读 `FRange` 列表（按文档顺序）。 */
    mergedRanges(): readonly FRange[] {
        if (this.cachedMergedRanges === undefined) {
            this.cachedMergedRanges = this.rawWorksheet.mergeCells.map(
                (m) => new FRange(this.host, m.startRow, m.startCol, m.endRow, m.endCol),
            );
        }
        return this.cachedMergedRanges;
    }

    // ------------------------------------------------------------------
    // 坐标定位、区域与稀疏遍历
    // ------------------------------------------------------------------

    /**
     * 按 A1 坐标（大小写不敏感）或 1-based `(row, col)` 获取单元格只读句柄 `FCell`。
     * 非法坐标抛出 `XlsxError('INVALID_CELL_REF')`；合法但 XML 缺失的格返回 `exists === false` 的句柄。
     */
    cell(ref: string): FCell;
    cell(row: number, col: number): FCell;
    cell(refOrRow: string | number, col?: number): FCell {
        if (typeof refOrRow === 'string') {
            const parsed = parseCellRef(refOrRow);
            if (parsed === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid cell reference ${JSON.stringify(refOrRow)} in ${this.path}`,
                    { path: this.path, cellRef: refOrRow },
                );
            }
            return this.buildCellHandle(parsed.row, parsed.col, parsed.ref);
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
                `Invalid cell coordinates (${String(refOrRow)}, ${String(col)}) in ${this.path}`,
                { path: this.path },
            );
        }
        return this.buildCellHandle(refOrRow, col);
    }

    /**
     * 按 `ST_Ref`（单格如 `'A1'` 或区域如 `'A1:C3'`，大小写不敏感）或 1-based 四角坐标获取 `FRange`。
     * 非法格式、非正整数或倒置范围抛出 `XlsxError('INVALID_CELL_REF')`。
     */
    range(ref: string): FRange;
    range(startRow: number, startCol: number, endRow: number, endCol: number): FRange;
    range(
        refOrStartRow: string | number,
        startCol?: number,
        endRow?: number,
        endCol?: number,
    ): FRange {
        if (typeof refOrStartRow === 'string') {
            const parsed = parseCellRange(refOrStartRow);
            if (parsed === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid cell range ${JSON.stringify(refOrStartRow)} in ${this.path}`,
                    { path: this.path, cellRef: refOrStartRow },
                );
            }
            return new FRange(
                this.host,
                parsed.startRow,
                parsed.startCol,
                parsed.endRow,
                parsed.endCol,
            );
        }
        if (
            !Number.isSafeInteger(refOrStartRow) ||
            refOrStartRow < 1 ||
            startCol === undefined ||
            !Number.isSafeInteger(startCol) ||
            startCol < 1 ||
            endRow === undefined ||
            !Number.isSafeInteger(endRow) ||
            endRow < 1 ||
            endCol === undefined ||
            !Number.isSafeInteger(endCol) ||
            endCol < 1 ||
            refOrStartRow > endRow ||
            startCol > endCol
        ) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid cell range coordinates (${String(refOrStartRow)}, ${String(startCol)}, ${String(endRow)}, ${String(endCol)}) in ${this.path}`,
                { path: this.path },
            );
        }
        return new FRange(this.host, refOrStartRow, startCol, endRow, endCol);
    }

    /** 按文档顺序稀疏遍历工作表内真实存在于 XML `<sheetData>` 中的全部单元格（不物化空格）。 */
    *iterCells(): IterableIterator<FCell> {
        for (const row of this.rawWorksheet.rows.values()) {
            for (const cell of row.cells.values()) {
                yield this.buildCellHandle(cell.row, cell.col, cell.ref);
            }
        }
    }

    /** 按 1-based 行号查找 `<row>` 元数据（非法行号抛 `XlsxError('INVALID_CELL_REF')`；稀疏缺失返回 `undefined`）。 */
    row(rowNumber: number): Row | undefined {
        if (!Number.isSafeInteger(rowNumber) || rowNumber < 1) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid 1-based row number ${String(rowNumber)} in ${this.path}`,
                { path: this.path },
            );
        }
        return this.rawWorksheet.rows.get(rowNumber);
    }

    /** 按 1-based 列号或 ASCII 列字母（如 `1` / `'A'` / `'aa'`）查找首个覆盖该列的 `<col>` 定义；非法参数抛 `XlsxError('INVALID_CELL_REF')`。 */
    col(col: number | string): Col | undefined {
        let colIndex: number;
        if (typeof col === 'string') {
            const parsed = parseColRef(col);
            if (parsed === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid column reference ${JSON.stringify(col)} in ${this.path}`,
                    { path: this.path, cellRef: col },
                );
            }
            colIndex = parsed;
        } else {
            if (!Number.isSafeInteger(col) || col < 1) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid 1-based column index ${String(col)} in ${this.path}`,
                    { path: this.path },
                );
            }
            colIndex = col;
        }
        return this.rawWorksheet.cols.find((c) => c.min <= colIndex && colIndex <= c.max);
    }

    // ------------------------------------------------------------------
    // 表级实体查询
    // ------------------------------------------------------------------

    /** 按 `<tableParts>` 顺序返回当前工作表的全部表格。 */
    tables(): readonly TablePart[] {
        return this.loadTableParts();
    }

    /** 按 `displayName` 或 `name` 查找当前工作表内的表格（大小写不敏感）。 */
    table(name: string): TablePart | undefined {
        this.loadTableParts();
        return this.cachedTableByLowerName?.get(normalizeName(name));
    }

    /** 返回当前工作表的全部超链接语义视图（自动经 `.rels` 解引用目标）。 */
    hyperlinks(): readonly FHyperlink[] {
        this.ensureHyperlinksLoaded();
        return this.cachedHyperlinks ?? [];
    }

    /** 返回当前工作表的全部传统批注语义视图（自动解引用作者与纯文本）。 */
    comments(): readonly FComment[] {
        this.ensureCommentsLoaded();
        return this.cachedComments ?? [];
    }

    /** 返回当前工作表的全部线程批注语义视图（自动经 `wb.person()` 解引用作者与 `@mention`）。 */
    threadedComments(): readonly FThreadedComment[] {
        this.ensureThreadedCommentsLoaded();
        return this.cachedThreadedComments ?? [];
    }

    /** 首次调用时按需解析并缓存工作表底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.rawWorksheet.xmlDocument();
    }

    // ------------------------------------------------------------------
    // 内部按需加载、解引用与反查索引
    // ------------------------------------------------------------------

    private buildCellHandle(row: number, col: number, normalizedRef?: string): FCell {
        const partModel = this.rawWorksheet.rows.get(row)?.cells.get(col);
        const ref = partModel?.ref ?? normalizedRef ?? formatCellRef(row, col);
        return new FCell(this.host, ref, row, col, partModel);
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

    private resolveRichText(cell: Cell): RichText | undefined {
        if (cell.t === 'inlineStr') {
            return cell.is;
        }
        if (cell.t !== 's') {
            return undefined;
        }
        if (cell.v === undefined || cell.v.trim().length === 0) {
            return undefined;
        }
        const index = parseUnsignedInt(cell.v);
        if (index === undefined) {
            throw new XlsxError(
                'INVALID_SHARED_STRING_INDEX',
                `Invalid shared string index ${JSON.stringify(cell.v)} at cell ${cell.ref}`,
                { path: this.path, cellRef: cell.ref },
            );
        }
        const sst = this.getSharedStringsPart();
        if (sst === undefined || index >= sst.si.length) {
            throw new XlsxError(
                'INVALID_SHARED_STRING_INDEX',
                `Shared string index ${index} out of bounds (size=${sst?.si.length ?? 0}) at cell ${cell.ref}`,
                { path: this.path, cellRef: cell.ref },
            );
        }
        return sst.si[index];
    }

    private loadTableParts(): readonly TablePart[] {
        if (this.cachedTableParts !== undefined) {
            return this.cachedTableParts;
        }
        const tables: TablePart[] = [];
        const byLowerName = new Map<string, TablePart>();
        const indexed: IndexedRange<TablePart>[] = [];
        for (const ref of this.rawWorksheet.tableParts) {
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
            const parsed = parseTablePart(target);
            tables.push(parsed);
            const displayKey = normalizeName(parsed.displayName);
            if (!byLowerName.has(displayKey)) {
                byLowerName.set(displayKey, parsed);
            }
            if (parsed.name !== undefined) {
                const nameKey = normalizeName(parsed.name);
                if (!byLowerName.has(nameKey)) {
                    byLowerName.set(nameKey, parsed);
                }
            }
            const parsedRange = parseCellRange(parsed.ref);
            if (parsedRange !== undefined) {
                indexed.push({ range: parsedRange, item: parsed });
            }
        }
        this.cachedTableParts = tables;
        this.cachedTableByLowerName = byLowerName;
        this.cachedIndexedTables = indexed;
        return tables;
    }

    private loadDrawingPart(): DrawingPart | undefined {
        if (this.drawingLoaded) {
            return this.cachedDrawingPart;
        }
        const ref = this.rawWorksheet.drawing;
        if (ref === undefined) {
            this.drawingLoaded = true;
            return undefined;
        }
        const parsed = this.resolveDrawing(this.rawPart, ref.rId);
        this.cachedDrawingPart = parsed;
        this.drawingLoaded = true;
        return parsed;
    }

    private loadChartParts(): readonly ChartPart[] {
        if (this.cachedChartParts !== undefined) {
            return this.cachedChartParts;
        }
        const drawing = this.loadDrawingPart();
        const charts = drawing !== undefined ? this.getDrawingChartParts(drawing) : [];
        this.cachedChartParts = charts;
        return charts;
    }

    private ensureHyperlinksLoaded(): void {
        if (this.cachedHyperlinks !== undefined) {
            return;
        }
        const list: FHyperlink[] = [];
        const indexed: IndexedRange<FHyperlink>[] = [];
        for (const h of this.rawWorksheet.hyperlinks) {
            const parsedRange = parseCellRange(h.ref);
            if (parsedRange === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid hyperlink ref ${JSON.stringify(h.ref)} in ${this.path}`,
                    { path: this.path, cellRef: h.ref },
                );
            }
            let target: string | undefined;
            if (h.rId !== undefined) {
                const rel = this.rawPart.relationship(h.rId);
                if (rel === undefined || !isOfficeRelType(rel.type, 'hyperlink')) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Hyperlink relationship ${JSON.stringify(h.rId)} not found or has unexpected type in ${this.path}`,
                        { path: this.path, cellRef: h.ref },
                    );
                }
                target =
                    rel.targetMode === 'External'
                        ? rel.target
                        : (this.rawPart.resolveRelTarget(h.rId) ?? rel.target);
            }
            const range = new FRange(
                this.host,
                parsedRange.startRow,
                parsedRange.startCol,
                parsedRange.endRow,
                parsedRange.endCol,
            );
            const item: FHyperlink = {
                ref: range.ref,
                range,
                target,
                location: h.location,
                tooltip: h.tooltip,
                display: h.display,
                partModel: h,
            };
            list.push(item);
            indexed.push({ range: parsedRange, item });
        }
        this.cachedHyperlinks = list;
        this.cachedIndexedHyperlinks = indexed;
    }

    private ensureCommentsLoaded(): void {
        if (this.cachedComments !== undefined) {
            return;
        }
        const part = this.loadComments();
        if (part === undefined) {
            this.cachedComments = [];
            this.cachedCommentsByCellKey = new Map();
            return;
        }
        const list: FComment[] = [];
        const byCellKey = new Map<string, FComment>();
        for (const comment of part.commentList) {
            const author = part.authors[comment.authorId] ?? '';
            const item: FComment = {
                ref: comment.ref,
                author,
                text: richTextToPlainText(comment.text),
                richText: comment.text,
                partModel: comment,
            };
            list.push(item);
            const parsed = parseCellRef(comment.ref);
            if (parsed !== undefined) {
                const key = cellCoordKey(parsed.row, parsed.col);
                if (!byCellKey.has(key)) {
                    byCellKey.set(key, item);
                }
            }
        }
        this.cachedComments = list;
        this.cachedCommentsByCellKey = byCellKey;
    }

    private ensureThreadedCommentsLoaded(): void {
        if (this.cachedThreadedComments !== undefined) {
            return;
        }
        const part = this.loadThreadedComments();
        if (part === undefined) {
            this.cachedThreadedComments = [];
            this.cachedThreadedByCellKey = new Map();
            this.cachedIndexedThreadedComments = [];
            return;
        }
        const list: FThreadedComment[] = [];
        const byUpperId = new Map<string, FThreadedComment>();
        for (const tc of part.threadedComments) {
            const item: FThreadedComment = {
                id: tc.id,
                parentId: tc.parentId,
                ref: tc.ref,
                createdAt: tc.dT,
                done: tc.done,
                author: tc.personId !== undefined ? this.getPerson(tc.personId) : undefined,
                text: tc.text,
                mentions: tc.mentions.map((m) => ({
                    person: this.getPerson(m.mentionpersonId),
                    mentionId: m.mentionId,
                    startIndex: m.startIndex,
                    length: m.length,
                    partModel: m,
                })),
                partModel: tc,
            };
            list.push(item);
            if (tc.id !== undefined) {
                byUpperId.set(tc.id.toUpperCase(), item);
            }
        }

        const indexed: IndexedRange<FThreadedComment>[] = [];
        const byCellKey = new Map<string, FThreadedComment[]>();
        let hasMultiCellRange = false;

        for (const item of list) {
            const effectiveRef = resolveThreadedEffectiveRef(item, byUpperId);
            if (effectiveRef === undefined) {
                continue;
            }
            const parsedRange = parseCellRange(effectiveRef);
            if (parsedRange === undefined) {
                continue;
            }
            indexed.push({ range: parsedRange, item });
            if (
                parsedRange.startRow === parsedRange.endRow &&
                parsedRange.startCol === parsedRange.endCol
            ) {
                const key = cellCoordKey(parsedRange.startRow, parsedRange.startCol);
                const bucket = byCellKey.get(key);
                if (bucket !== undefined) {
                    bucket.push(item);
                } else {
                    byCellKey.set(key, [item]);
                }
            } else {
                hasMultiCellRange = true;
            }
        }

        this.cachedThreadedComments = list;
        this.cachedThreadedByCellKey = hasMultiCellRange ? undefined : byCellKey;
        this.cachedIndexedThreadedComments = indexed;
    }

    private findMergedRangeAt(row: number, col: number): FRange | undefined {
        for (const range of this.mergedRanges()) {
            if (
                row >= range.startRow &&
                row <= range.endRow &&
                col >= range.startCol &&
                col <= range.endCol
            ) {
                return range;
            }
        }
        return undefined;
    }

    private findHyperlinkAt(row: number, col: number): FHyperlink | undefined {
        this.ensureHyperlinksLoaded();
        for (const entry of this.cachedIndexedHyperlinks ?? []) {
            if (rangeContains(entry.range, row, col)) {
                return entry.item;
            }
        }
        return undefined;
    }

    private findCommentAt(row: number, col: number): FComment | undefined {
        this.ensureCommentsLoaded();
        return this.cachedCommentsByCellKey?.get(cellCoordKey(row, col));
    }

    private findThreadedCommentsAt(row: number, col: number): readonly FThreadedComment[] {
        this.ensureThreadedCommentsLoaded();
        if (this.cachedThreadedByCellKey !== undefined) {
            return this.cachedThreadedByCellKey.get(cellCoordKey(row, col)) ?? [];
        }
        const out: FThreadedComment[] = [];
        for (const entry of this.cachedIndexedThreadedComments ?? []) {
            if (rangeContains(entry.range, row, col)) {
                out.push(entry.item);
            }
        }
        return out;
    }

    private findTableAt(row: number, col: number): TablePart | undefined {
        this.loadTableParts();
        for (const entry of this.cachedIndexedTables ?? []) {
            if (rangeContains(entry.range, row, col)) {
                return entry.item;
            }
        }
        return undefined;
    }

    private findDataValidationsAt(row: number, col: number): readonly DataValidation[] {
        if (this.cachedIndexedDataValidations === undefined) {
            const indexed: IndexedSqref<DataValidation>[] = [];
            for (const dv of this.rawWorksheet.dataValidations?.dataValidations ?? []) {
                const ranges = parseSqref(dv.sqref);
                if (ranges !== undefined) {
                    indexed.push({ ranges, item: dv });
                }
            }
            this.cachedIndexedDataValidations = indexed;
        }
        const out: DataValidation[] = [];
        for (const entry of this.cachedIndexedDataValidations) {
            if (entry.ranges.some((r) => rangeContains(r, row, col))) {
                out.push(entry.item);
            }
        }
        return out;
    }

    private findConditionalFormattingsAt(
        row: number,
        col: number,
    ): readonly ConditionalFormatting[] {
        if (this.cachedIndexedConditionalFormattings === undefined) {
            const indexed: IndexedSqref<ConditionalFormatting>[] = [];
            for (const cf of this.rawWorksheet.conditionalFormattings) {
                if (cf.sqref === undefined) {
                    continue;
                }
                const ranges = parseSqref(cf.sqref);
                if (ranges !== undefined) {
                    indexed.push({ ranges, item: cf });
                }
            }
            this.cachedIndexedConditionalFormattings = indexed;
        }
        const out: ConditionalFormatting[] = [];
        for (const entry of this.cachedIndexedConditionalFormattings) {
            if (entry.ranges.some((r) => rangeContains(r, row, col))) {
                out.push(entry.item);
            }
        }
        return out;
    }
}

function normalizeName(name: string): string {
    return name.toLowerCase().toUpperCase();
}

function cellCoordKey(row: number, col: number): string {
    return `${row}:${col}`;
}

function resolveThreadedEffectiveRef(
    item: FThreadedComment,
    byUpperId: ReadonlyMap<string, FThreadedComment>,
): string | undefined {
    if (item.ref !== undefined) {
        return item.ref;
    }
    let currentParentId = item.parentId;
    const visited = new Set<string>();
    if (item.id !== undefined) {
        visited.add(item.id.toUpperCase());
    }
    while (currentParentId !== undefined) {
        const key = currentParentId.toUpperCase();
        if (visited.has(key)) {
            return undefined;
        }
        visited.add(key);
        const parent = byUpperId.get(key);
        if (parent === undefined) {
            return undefined;
        }
        if (parent.ref !== undefined) {
            return parent.ref;
        }
        currentParentId = parent.parentId;
    }
    return undefined;
}
