import type { ChartExPart, ChartPart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import {
    formatCellRef,
    parseCellRef,
    parseColRef,
    parseLenientCellRange,
    parseWorksheetRange,
} from '../../common/cell-ref.js';
import { isOfficeRelType } from '../../common/namespace.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { CommentsPart } from '../../parts/comments/index.js';
import type { ConnectionsPart } from '../../parts/connections/model.js';
import type { DrawingPart } from '../../parts/drawing/index.js';
import type { MetadataPart } from '../../parts/metadata/index.js';
import type { Person } from '../../parts/persons/index.js';
import type { PivotTablePart } from '../../parts/pivot-table/index.js';
import type { QueryTablePart } from '../../parts/query-table/model.js';
import type { SharedStringsPart } from '../../parts/shared-strings/index.js';
import type { RichText } from '../../parts/shared/rich-text.js';
import type { SlicersPart } from '../../parts/slicers/index.js';
import type { TablePart } from '../../parts/table/index.js';
import { THREADED_COMMENT_REL_TYPE } from '../../parts/threaded-comments/index.js';
import type { ThreadedCommentsPart } from '../../parts/threaded-comments/index.js';
import type { SheetState } from '../../parts/workbook/index.js';
import type { Cell, WorksheetPart } from '../../parts/worksheet/index.js';
import { wrapDrawingObjects } from '../drawing.js';
import type { FDrawingObject, FDrawingPicture, FDrawingShape } from '../drawing.js';
import { createLazySingleRelPart } from '../shared/lazy-rel-part.js';
import type { StyleLookup } from '../style.js';
import type { WorkbookRelLoader } from '../workbook/rel-loader.js';
import { resolveCellValue } from './cell-value.js';
import { FCell } from './cell.js';
import { FCol } from './col.js';
import type { FConditionalFormatting } from './conditional-formatting.js';
import type { FDataValidation } from './data-validation.js';
import type {
    FComment,
    FHyperlink,
    FThreadedComment,
    WorksheetFacadeHost,
    WorksheetParts,
} from './entities.js';
import { WorksheetFormulaIndex } from './formula.js';
import { WorksheetEntityIndex } from './indexes.js';
import { FRange } from './range.js';
import { FRow } from './row.js';
import { FTable } from './table.js';

function exceedsWorksheetGrid(endRow: number, endCol: number): boolean {
    return endRow > 1_048_576 || endCol > 16_384;
}

/**
 * 电子表格中的单张普通工作表高层门面；通过 `ws.parts` 统一暴露 1:1 OOXML Part Model，
 * 顶层聚焦坐标/区域定位、稀疏遍历与跨 Part 语义反查。
 * @public
 */
export class FWorksheet {
    private readonly rawWorksheet: WorksheetPart;
    private readonly host: WorksheetFacadeHost;
    private readonly entities: WorksheetEntityIndex;
    private readonly formulas: WorksheetFormulaIndex;
    private readonly getSharedStringsPart: () => SharedStringsPart | undefined;
    private readonly relLoader: WorkbookRelLoader;
    private readonly getChartExParts: (drawing: DrawingPart) => readonly ChartExPart[];
    private readonly loadComments: () => CommentsPart | undefined;
    private readonly loadThreadedComments: () => ThreadedCommentsPart | undefined;

    private drawingLoaded = false;
    private cachedDrawingVariant:
        | { readonly drawing: DrawingPart; readonly strict: boolean }
        | undefined;
    private cachedDrawingObjects: readonly FDrawingObject[] | undefined;
    private cachedShapes: readonly FDrawingShape[] | undefined;
    private cachedPictures: readonly FDrawingPicture[] | undefined;
    private cachedTableParts: readonly TablePart[] | undefined;
    private cachedPivotTables: readonly PivotTablePart[] | undefined;
    private cachedQueryTables: readonly QueryTablePart[] | undefined;
    private cachedSlicers: readonly SlicersPart[] | undefined;
    private cachedChartParts: readonly ChartPart[] | undefined;
    private cachedChartExParts: readonly ChartExPart[] | undefined;
    private dimensionLoaded = false;
    private cachedDimension: FRange | undefined;
    private usedRangeLoaded = false;
    private cachedUsedRange: FRange | undefined;
    private cachedMergedRanges: readonly FRange[] | undefined;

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
        worksheetNamespace: string,
        styles: StyleLookup,
        date1904: boolean,
        getSharedStrings: () => readonly string[],
        getSharedStringsPart: () => SharedStringsPart | undefined,
        getPerson: (id: string) => Person | undefined,
        relLoader: WorkbookRelLoader,
        getChartExParts: (drawing: DrawingPart) => readonly ChartExPart[],
        getMetadataPart: () => MetadataPart | undefined,
        resolveRichValue: WorksheetFacadeHost['resolveRichValue'],
        getConnections: () => ConnectionsPart | undefined,
    ) {
        this.tabIndex = tabIndex;
        this.name = name;
        this.sheetId = sheetId;
        this.state = state;
        this.path = part.path;
        this.rawPart = part.rawPart;
        this.rawWorksheet = part;
        this.getSharedStringsPart = getSharedStringsPart;
        this.relLoader = relLoader;
        this.getChartExParts = getChartExParts;

        this.loadComments = createLazySingleRelPart({
            source: part.rawPart,
            ownerLabel: `Worksheet ${part.path}`,
            relLabel: 'comments',
            match: (rel) => isOfficeRelType(rel.type, 'comments'),
            parse: (target) => relLoader.parseCommentsPartCached(target),
            errorCode: 'INVALID_COMMENTS',
        });
        this.loadThreadedComments = createLazySingleRelPart({
            source: part.rawPart,
            ownerLabel: `Worksheet ${part.path}`,
            relLabel: 'threadedComment',
            match: (rel) => rel.type === THREADED_COMMENT_REL_TYPE,
            parse: (target) => relLoader.parseThreadedCommentsPartCached(target),
            errorCode: 'INVALID_THREADED_COMMENTS',
        });

        const valueOptions = {
            date1904,
            partPath: this.path,
            get sharedStrings() {
                return getSharedStrings();
            },
        };
        this.host = {
            worksheet: this,
            path: this.path,
            rawWorksheet: this.rawWorksheet,
            worksheetNamespace,
            createCell: (row, col, ref) => this.buildCellHandle(row, col, ref),
            resolveDifferentialStyle: (index) => styles.differential(index, this.path),
            resolveInlineDifferentialStyle: (dxf) => styles.inlineDifferential(dxf, this.path),
            resolveDeclaredStyle: (index) => styles.declared(index, this.path),
            resolveCellStyle: (index) => styles.selected(index, this.path),
            resolveCellValue: (cell) => resolveCellValue(cell, valueOptions),
            resolveCellRichText: (cell) => this.resolveRichText(cell),
            resolveRichValue,
            resolveCellFormula: (row, col, cell) => this.formulas.resolveAt(row, col, cell),
            findMergedRange: (row, col) => this.findMergedRangeAt(row, col),
            findHyperlink: (row, col) => this.entities.findHyperlinkAt(row, col),
            findComment: (row, col) => this.entities.findCommentAt(row, col),
            findThreadedComments: (row, col) => this.entities.findThreadedCommentsAt(row, col),
            findTable: (row, col) => this.entities.findTableAt(row, col),
            findDataValidations: (row, col) => this.entities.findDataValidationsAt(row, col),
            findConditionalFormattings: (row, col) =>
                this.entities.findConditionalFormattingsAt(row, col),
        };

        this.entities = new WorksheetEntityIndex(
            this.rawPart,
            this.rawWorksheet,
            this.host,
            (table) =>
                new FTable(
                    this.host,
                    table,
                    relLoader.createTableQueryLoader(table.rawPart),
                    getConnections,
                ),
            this.loadComments,
            this.loadThreadedComments,
            getPerson,
        );
        this.formulas = new WorksheetFormulaIndex(this.rawWorksheet, this.host, getMetadataPart);

        this.parts = {
            worksheet: part,
            namedSheetViews: relLoader.createNamedSheetViewsLoader(part.rawPart),
            tables: () => {
                this.cachedTableParts ??= relLoader.resolveTablePartsForWorksheet(part);
                return this.cachedTableParts;
            },
            singleXmlCells: relLoader.createSingleXmlCellsLoader(this.rawPart),
            pivotTables: () => this.loadPivotTables(),
            queryTables: () => this.loadQueryTables(),
            comments: () => this.loadComments(),
            threadedComments: () => this.loadThreadedComments(),
            drawing: () => this.loadDrawingPart(),
            legacyDrawing: () =>
                relLoader.resolveLegacyDrawingForPart(part.rawPart, part.legacyDrawing?.rId),
            drawingHF: () =>
                part.drawingHF && relLoader.resolveDrawingForPart(part.rawPart, part.drawingHF.rId),
            legacyDrawingHF: () =>
                relLoader.resolveLegacyDrawingForPart(part.rawPart, part.legacyDrawingHF?.rId),
            charts: () => this.loadChartParts(),
            slicers: () => this.loadSlicers(),
            timelines: relLoader.createTimelinesLoader(part),
            formControlProperties: relLoader.createFormControlPropertiesLoader(part),
            chartExs: () => this.loadChartExParts(),
            ...relLoader.createDiagramLoaders(() => this.parts.drawing()),
        };
    }

    // ------------------------------------------------------------------
    // 范围与合并区域
    // ------------------------------------------------------------------

    // 声明沿用 Part 的词法边界，range() 对调用方输入另有网格上限检查。
    private declaredRange(ref: string): FRange {
        const parsed = parseWorksheetRange(ref)?.range;
        if (parsed === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid declared range ${JSON.stringify(ref)} in ${this.path}`,
                {
                    path: this.path,
                    cellRef: ref,
                },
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

    /** 工作表 XML `<dimension ref="..."/>` 声明的范围（省略时为 `undefined`）。 */
    dimension(): FRange | undefined {
        if (!this.dimensionLoaded) {
            const dim = this.rawWorksheet.dimension;
            this.cachedDimension = dim === undefined ? undefined : this.declaredRange(dim.ref);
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
            this.cachedMergedRanges = this.rawWorksheet.mergeCells.map((m) =>
                this.declaredRange(m.ref),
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
     * 按 A1 引用（单格或矩形区域，大小写不敏感）或 1-based 起止坐标获取 `FRange`。
     * 各端点的列名和行号前可分别带 `$`，如 `'$A1:C$3'`，返回的 `ref` 为 `'A1:C3'`。
     * 非法格式、非正整数、超出 Excel 网格或起止倒置时抛出 `XlsxError('INVALID_CELL_REF')`。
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
            const parsed = parseLenientCellRange(refOrStartRow)?.range;
            if (parsed === undefined || exceedsWorksheetGrid(parsed.endRow, parsed.endCol)) {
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
            startCol > endCol ||
            exceedsWorksheetGrid(endRow, endCol)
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

    /** 按 1-based 行号获取只读行句柄。 */
    row(rowNumber: number): FRow {
        if (!Number.isSafeInteger(rowNumber) || rowNumber < 1) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid 1-based row number ${String(rowNumber)} in ${this.path}`,
                { path: this.path },
            );
        }
        return new FRow(this.host, rowNumber, this.rawWorksheet.rows.get(rowNumber));
    }

    /** 按 1-based 列号或 ASCII 列字母获取只读列句柄。 */
    col(col: number | string): FCol {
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
        const model = this.rawWorksheet.cols.findLast(
            (c) => c.min <= colIndex && colIndex <= c.max,
        );
        return new FCol(this.host, colIndex, model);
    }

    // ------------------------------------------------------------------
    // 表级实体查询
    // ------------------------------------------------------------------

    /** 按 `<tableParts>` 顺序返回表格门面。行列声明与区域冲突时抛出 INVALID_TABLE。 */
    tables(): readonly FTable[] {
        return this.entities.tables();
    }

    /** 按 `displayName` 或 `name` 查找当前工作表内的表格（大小写不敏感）。 */
    table(name: string): FTable | undefined {
        return this.entities.tableByName(name);
    }

    /** 返回当前工作表的全部超链接语义视图（自动经 `.rels` 解引用目标）。 */
    hyperlinks(): readonly FHyperlink[] {
        return this.entities.hyperlinks();
    }

    /** 按文档顺序返回全部数据验证规则，先标准规则，再各根级 x14 扩展中的规则。 */
    dataValidations(): readonly FDataValidation[] {
        return this.entities.dataValidations();
    }

    /** 按文档顺序返回条件格式块，先标准块，再含独立规则的 x14 块。 */
    conditionalFormattings(): readonly FConditionalFormatting[] {
        return this.entities.conditionalFormattings();
    }

    /** 返回当前工作表的全部传统批注语义视图（自动解引用作者与纯文本）。 */
    comments(): readonly FComment[] {
        return this.entities.comments();
    }

    /** 返回当前工作表的全部线程批注语义视图（自动经 `wb.person()` 解引用作者与 `@mention`）。 */
    threadedComments(): readonly FThreadedComment[] {
        return this.entities.threadedComments();
    }

    /** 按文档顺序展开 MCE 兼容分支后返回当前工作表的顶层绘图对象（无绘图部件时返回空数组，保留组合层级）。 */
    drawingObjects(): readonly FDrawingObject[] {
        if (this.cachedDrawingObjects === undefined) {
            const loaded = this.loadDrawingVariant();
            this.cachedDrawingObjects =
                loaded === undefined
                    ? []
                    : wrapDrawingObjects(
                          loaded.drawing,
                          loaded.strict,
                          (rId) => this.relLoader.resolveSingleChart(loaded.drawing, rId),
                          (rId) => this.relLoader.resolveSingleChartEx(loaded.drawing, rId),
                      );
        }
        return this.cachedDrawingObjects;
    }

    /** 仅返回直接顶层形状对象的子集投影（不拍平组合图形）。 */
    shapes(): readonly FDrawingShape[] {
        this.cachedShapes ??= this.drawingObjects().filter(
            (object): object is FDrawingShape => object.kind === 'shape',
        );
        return this.cachedShapes;
    }

    /** 仅返回直接顶层图片对象的子集投影（不拍平组合图形）。 */
    pictures(): readonly FDrawingPicture[] {
        this.cachedPictures ??= this.drawingObjects().filter(
            (object): object is FDrawingPicture => object.kind === 'picture',
        );
        return this.cachedPictures;
    }

    /** 首次调用时按需解析并缓存工作表底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.rawWorksheet.xmlDocument();
    }

    // ------------------------------------------------------------------
    // 内部解析辅助
    // ------------------------------------------------------------------

    private buildCellHandle(row: number, col: number, normalizedRef?: string): FCell {
        const partModel = this.rawWorksheet.rows.get(row)?.cells.get(col);
        const ref = partModel?.ref ?? normalizedRef ?? formatCellRef(row, col);
        return new FCell(this.host, ref, row, col, partModel);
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

    private loadQueryTables(): readonly QueryTablePart[] {
        this.cachedQueryTables ??= this.relLoader.resolveQueryTablesForWorksheet(this.rawWorksheet);
        return this.cachedQueryTables;
    }

    private loadPivotTables(): readonly PivotTablePart[] {
        this.cachedPivotTables ??= this.relLoader.resolvePivotTablesForPart(this.rawPart);
        return this.cachedPivotTables;
    }

    private loadSlicers(): readonly SlicersPart[] {
        this.cachedSlicers ??= this.relLoader.resolveSlicersForWorksheet(this.rawWorksheet);
        return this.cachedSlicers;
    }

    private loadDrawingVariant():
        | { readonly drawing: DrawingPart; readonly strict: boolean }
        | undefined {
        if (this.drawingLoaded) {
            return this.cachedDrawingVariant;
        }
        const ref = this.rawWorksheet.drawing;
        if (ref === undefined) {
            this.drawingLoaded = true;
            return undefined;
        }
        const loaded = this.relLoader.resolveDrawingWithVariantForPart(this.rawPart, ref.rId);
        this.cachedDrawingVariant = loaded;
        this.drawingLoaded = true;
        return loaded;
    }

    private loadDrawingPart(): DrawingPart | undefined {
        return this.loadDrawingVariant()?.drawing;
    }

    private loadChartParts(): readonly ChartPart[] {
        if (this.cachedChartParts !== undefined) {
            return this.cachedChartParts;
        }
        const drawing = this.loadDrawingPart();
        const charts = drawing !== undefined ? this.relLoader.resolveChartsForDrawing(drawing) : [];
        this.cachedChartParts = charts;
        return charts;
    }

    private loadChartExParts(): readonly ChartExPart[] {
        if (this.cachedChartExParts !== undefined) {
            return this.cachedChartExParts;
        }
        const drawing = this.loadDrawingPart();
        const charts = drawing !== undefined ? this.getChartExParts(drawing) : [];
        this.cachedChartExParts = charts;
        return charts;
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
}
