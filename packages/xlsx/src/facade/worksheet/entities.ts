import type {
    ChartExPart,
    ChartPart,
    DiagramColorsPart,
    DiagramDataPart,
    DiagramDrawingPart,
    DiagramLayoutPart,
    DiagramQuickStylePart,
} from '@ooxml-inspector/drawingml';
import type { TimelinesPart } from '../../parts/timelines/model.js';

import type { CommentsPart, SheetComment } from '../../parts/comments/index.js';
import type { DrawingPart } from '../../parts/drawing/index.js';
import type { FormControlPropertiesPart } from '../../parts/form-control-properties/index.js';
import type { NamedSheetViewsPart } from '../../parts/named-sheet-views/model.js';
import type { Person } from '../../parts/persons/index.js';
import type { PivotTablePart } from '../../parts/pivot-table/index.js';
import type { QueryTablePart } from '../../parts/query-table/model.js';
import type { RichText } from '../../parts/shared/rich-text.js';
import type { SlicersPart } from '../../parts/slicers/index.js';
import type { Dxf } from '../../parts/styles/index.js';
import type { TablePart } from '../../parts/table/index.js';
import type {
    ThreadedComment,
    ThreadedCommentMention,
    ThreadedCommentsPart,
} from '../../parts/threaded-comments/index.js';
import type { VmlDrawingPart } from '../../parts/vml-drawing/index.js';
import type { Cell, Hyperlink, WorksheetPart } from '../../parts/worksheet/index.js';
import type { SingleXmlCellsPart } from '../../parts/xml-maps/model.js';
import type { FDeclaredStyle, FDifferentialStyle, FStyle } from '../style.js';
import type { ResolvedCellValue } from './cell-value.js';
import type { FCell } from './cell.js';
import type { FConditionalFormatting } from './conditional-formatting.js';
import type { FDataValidation } from './data-validation.js';
import type { FFormula } from './formula.js';
import type { FWorksheet } from './index.js';
import type { FRange } from './range.js';
import type { FRichValue } from './rich-value.js';
import type { FTable } from './table.js';

/**
 * 工作表及关联子 Part 的 1:1 OOXML Part Model 统一按需访问入口（挂载在 `ws.parts`）。
 * @public
 */
export interface WorksheetParts {
    /** 当前工作表 `xl/worksheets/sheet*.xml` 的忠实只读模型。 */
    readonly worksheet: WorksheetPart;
    /** 通过工作表隐式关系按需读取命名视图。无关系返回 undefined。 */
    namedSheetViews(): NamedSheetViewsPart | undefined;
    /** 按 `<tableParts>` 顺序按需流式解析并缓存工作表关联的全部 `TablePart`。 */
    tables(): readonly TablePart[];
    /** 按 tableSingleCells 隐式关系读取单格 XML 绑定，无关系返回 undefined，独立于表格和工作簿映射。 */
    singleXmlCells(): SingleXmlCellsPart | undefined;
    /** 按工作表关系的文档顺序读取并缓存透视表定义。 */
    pivotTables(): readonly PivotTablePart[];
    /** 先按工作表关系顺序，再按 tableParts 引用顺序读取查询表，保留重复位置。每个表格至多声明一条查询表关系。 */
    queryTables(): readonly QueryTablePart[];
    /** 按需流式解析并缓存工作表关联的传统批注 Part（无 `comments` 关系时返回 `undefined`）。 */
    comments(): CommentsPart | undefined;
    /** 按需流式解析并缓存工作表关联的线程批注 Part（无 `threadedComment` 关系时返回 `undefined`）。 */
    threadedComments(): ThreadedCommentsPart | undefined;
    /** 按需流式解析并缓存工作表关联的绘图 Part（无 `<drawing>` 引用时返回 `undefined`）。 */
    drawing(): DrawingPart | undefined;
    /** 沿工作表 legacyDrawing 按需读取传统绘图。无引用返回 undefined，关系或目标结构错误在访问时报告。 */
    legacyDrawing(): VmlDrawingPart | undefined;
    /** 沿 drawingHF 读取页眉页脚绘图。无直接引用返回 undefined，关系与目标错误在访问时报告。 */
    drawingHF(): DrawingPart | undefined;
    /** 沿 legacyDrawingHF 读取页眉页脚 VML。无直接引用返回 undefined，关系与目标错误在访问时报告。 */
    legacyDrawingHF(): VmlDrawingPart | undefined;
    /** 按锚点顺序按需流式解析并缓存工作表绘图内各分支引用的普通图表 Part。 */
    charts(): readonly ChartPart[];
    /** 按 slicerList 的引用顺序读取视图 Part。每份 Part 可包含多个切片器。 */
    slicers(): readonly SlicersPart[];
    /** 按工作表扩展的引用顺序加载时间线部件，保留重复位置。 */
    timelines(): readonly TimelinesPart[];
    /** 按控件声明顺序读取所有表单属性，包含选择和回退分支，跳过嵌入控件持久化关系。 */
    formControlProperties(): readonly FormControlPropertiesPart[];
    /** 只读取指定 control.rId 的表单属性。未声明或指向嵌入控件持久化关系时返回 undefined。 */
    formControlProperties(rId: string): FormControlPropertiesPart | undefined;
    /** 按锚点和各分支声明顺序读取 ChartEx 部件，保留重复引用。 */
    chartExs(): readonly ChartExPart[];
    /** 按主绘图锚点和全部分支的声明顺序读取 SmartArt 数据，保留重复引用。 */
    diagramData(): readonly DiagramDataPart[];
    /** 按图示数据扩展的顺序，从主绘图的关系表读取 SmartArt 绘图缓存。 */
    diagramDrawings(): readonly DiagramDrawingPart[];
    /** 按主绘图中的 r:lo 声明顺序读取 SmartArt 布局。 */
    diagramLayouts(): readonly DiagramLayoutPart[];
    /** 按主绘图中的 r:cs 声明顺序读取 SmartArt 配色。 */
    diagramColors(): readonly DiagramColorsPart[];
    /** 按主绘图中的 r:qs 声明顺序读取 SmartArt 快速样式。 */
    diagramQuickStyles(): readonly DiagramQuickStylePart[];
}

/**
 * 工作表超链接语义视图（自动经 `.rels` 解引用外链 URL / 内部目标，保留原始 `partModel`）。
 * @public
 */
export interface FHyperlink {
    readonly ref: string;
    readonly range: FRange;
    /** 由 `rId` 经工作表 `.rels` 解引用的外链 URL 或内部目标路径（纯站内 `location` 跳转时为 `undefined`）。 */
    readonly target: string | undefined;
    readonly location: string | undefined;
    readonly tooltip: string | undefined;
    readonly display: string | undefined;
    readonly partModel: Hyperlink;
}

/**
 * 工作表传统批注语义视图（自动解引用 `author` 与纯文本 `text`，同时保留 `richText` 与 `partModel`）。
 * @public
 */
export interface FComment {
    readonly ref: string;
    readonly author: string;
    readonly text: string;
    readonly richText: RichText;
    readonly partModel: SheetComment;
}

/**
 * 线程批注 `@mention` 语义视图（自动经 `wb.person()` 解引用人员信息）。
 * @public
 */
export interface FThreadedCommentMention {
    readonly person: Person | undefined;
    readonly mentionId: string;
    readonly startIndex: number;
    readonly length: number;
    readonly partModel: ThreadedCommentMention;
}

/**
 * 工作表线程批注语义视图（自动经 `wb.person()` 解引用作者与 `@mention`，保留 `partModel`）。
 * @public
 */
export interface FThreadedComment {
    readonly id: string | undefined;
    readonly parentId: string | undefined;
    readonly ref: string | undefined;
    /** 创建/修改时间（对应 `partModel.dT`）。 */
    readonly createdAt: string | undefined;
    readonly done: boolean | undefined;
    readonly author: Person | undefined;
    readonly text: string | undefined;
    readonly mentions: readonly FThreadedCommentMention[];
    readonly partModel: ThreadedComment;
}

/**
 * 工作表只读句柄通过此内部契约调用 `FWorksheet`。
 * @internal
 */
export interface WorksheetFacadeHost {
    readonly worksheet: FWorksheet;
    readonly path: string;
    readonly rawWorksheet: WorksheetPart;
    readonly worksheetNamespace: string;
    createCell(row: number, col: number, ref?: string): FCell;
    resolveCellStyle(index: number | undefined): FStyle | undefined;
    resolveDifferentialStyle(index: number): FDifferentialStyle;
    resolveInlineDifferentialStyle(dxf: Dxf): FDifferentialStyle;
    resolveDeclaredStyle(index: number | undefined): FDeclaredStyle | undefined;
    resolveCellValue(cell: Cell): ResolvedCellValue;
    resolveCellRichText(cell: Cell): RichText | undefined;
    resolveRichValue(vm: number, cellRef: string, sheetPath: string): FRichValue | undefined;
    resolveCellFormula(row: number, col: number, cell: Cell | undefined): FFormula | undefined;
    findMergedRange(row: number, col: number): FRange | undefined;
    findHyperlink(row: number, col: number): FHyperlink | undefined;
    findComment(row: number, col: number): FComment | undefined;
    findThreadedComments(row: number, col: number): readonly FThreadedComment[];
    findTable(row: number, col: number): FTable | undefined;
    findDataValidations(row: number, col: number): readonly FDataValidation[];
    findConditionalFormattings(row: number, col: number): readonly FConditionalFormatting[];
}
