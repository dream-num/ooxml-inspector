import type {
    ChartExPart,
    ChartPart,
    DiagramColorsPart,
    DiagramDataPart,
    DiagramDrawingPart,
    DiagramLayoutPart,
    DiagramQuickStylePart,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import type { ChartsheetPart } from '../parts/chartsheet/index.js';
import type { DrawingPart } from '../parts/drawing/index.js';
import type { VmlDrawingPart } from '../parts/vml-drawing/index.js';
import type { SheetState } from '../parts/workbook/index.js';
import { wrapDrawingObjects } from './drawing.js';
import type { FDrawingObject, FDrawingPicture, FDrawingShape } from './drawing.js';
import type { WorkbookRelLoader } from './workbook/rel-loader.js';

/**
 * 图表工作表及关联子 Part 的 1:1 OOXML Part Model 统一按需访问入口（挂载在 `cs.parts`）。
 * @public
 */
export interface ChartsheetParts {
    /** 当前图表工作表 `xl/chartsheets/sheet*.xml` 的忠实只读模型。 */
    readonly chartsheet: ChartsheetPart;
    /** 按需流式解析并缓存图表工作表关联的绘图 Part（`xl/drawings/drawing*.xml`）。 */
    drawing(): DrawingPart;
    /** 沿 drawingHF 读取页眉页脚绘图。无直接引用返回 undefined，关系与目标错误在访问时报告。 */
    drawingHF(): DrawingPart | undefined;
    /** 沿 legacyDrawingHF 读取页眉页脚 VML。无直接引用返回 undefined，关系与目标错误在访问时报告。 */
    legacyDrawingHF(): VmlDrawingPart | undefined;
    /** 按锚点顺序按需流式解析并缓存当前图表工作表绘图内各分支引用的普通图表 Part（`xl/charts/chart*.xml`）。 */
    charts(): readonly ChartPart[];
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
 * 电子表格中的单张独立图表工作表高层门面；内部封装忠实 Part Model `ChartsheetPart`，
 * 通过 `cs.parts` 与 `FWorkbook.parts` / `FWorksheet.parts` 保持完全对称的下钻结构。
 * @public
 */
export class FChartsheet {
    private readonly relLoader: WorkbookRelLoader;
    private cachedDrawingVariant:
        | { readonly drawing: DrawingPart; readonly strict: boolean }
        | undefined;
    private cachedChartParts: readonly ChartPart[] | undefined;
    private cachedChartExParts: readonly ChartExPart[] | undefined;
    private cachedDrawingObjects: readonly FDrawingObject[] | undefined;
    private cachedShapes: readonly FDrawingShape[] | undefined;
    private cachedPictures: readonly FDrawingPicture[] | undefined;

    /** 页签类型判别字面量（与 `FWorksheet` 构成判别联合 `FSheet`）。 */
    readonly kind = 'chartsheet' as const;
    /** 在 `workbook.xml` `<sheets>` 中的 0-based 原始位置（与 `activeTab`、`localSheetId` 同坐标系）。 */
    readonly tabIndex: number;
    /** 图表工作表标签名（`<sheet name="...">`）。 */
    readonly name: string;
    /** 工作簿内唯一数字标识（`<sheet sheetId="...">`）。 */
    readonly sheetId: number;
    /** 规范默认可见状态（`<sheet state>` 省略时默认为 `'visible'`）。 */
    readonly state: SheetState;
    /** 对应图表工作表 Part 的规范化 OPC 路径（如 `'/xl/chartsheets/sheet1.xml'`）。 */
    readonly path: string;
    /** 底层 OPC `Part`。 */
    readonly rawPart: Part;
    /** 图表工作表及关联子 Part 的 1:1 OOXML Part Model 统一入口。 */
    readonly parts: ChartsheetParts;

    /** @internal */
    constructor(
        tabIndex: number,
        name: string,
        sheetId: number,
        state: SheetState,
        part: ChartsheetPart,
        relLoader: WorkbookRelLoader,
    ) {
        this.tabIndex = tabIndex;
        this.name = name;
        this.sheetId = sheetId;
        this.state = state;
        this.path = part.path;
        this.rawPart = part.rawPart;
        this.relLoader = relLoader;
        this.parts = {
            chartsheet: part,
            drawing: () => this.loadDrawingVariant().drawing,
            drawingHF: () =>
                part.drawingHF && relLoader.resolveDrawingForPart(part.rawPart, part.drawingHF.rId),
            legacyDrawingHF: () =>
                relLoader.resolveLegacyDrawingForPart(part.rawPart, part.legacyDrawingHF?.rId),
            charts: () => this.loadChartParts(),
            chartExs: () => this.loadChartExParts(),
            ...relLoader.createDiagramLoaders(() => this.parts.drawing()),
        };
    }

    /** 按文档顺序展开 MCE 兼容分支后返回当前图表工作表的顶层绘图对象（保留组合层级）。 */
    drawingObjects(): readonly FDrawingObject[] {
        if (this.cachedDrawingObjects === undefined) {
            const { drawing, strict } = this.loadDrawingVariant();
            this.cachedDrawingObjects = wrapDrawingObjects(
                drawing,
                strict,
                (rId) => this.relLoader.resolveSingleChart(drawing, rId),
                (rId) => this.relLoader.resolveSingleChartEx(drawing, rId),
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

    /** 首次调用时按需解析并缓存图表工作表底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.parts.chartsheet.xmlDocument();
    }

    private loadDrawingVariant(): { readonly drawing: DrawingPart; readonly strict: boolean } {
        if (this.cachedDrawingVariant !== undefined) {
            return this.cachedDrawingVariant;
        }
        const loaded = this.relLoader.resolveDrawingWithVariantForPart(
            this.rawPart,
            this.parts.chartsheet.drawing.rId,
        );
        this.cachedDrawingVariant = loaded;
        return loaded;
    }

    private loadChartParts(): readonly ChartPart[] {
        if (this.cachedChartParts !== undefined) {
            return this.cachedChartParts;
        }
        const charts = this.relLoader.resolveChartsForDrawing(this.loadDrawingVariant().drawing);
        this.cachedChartParts = charts;
        return charts;
    }

    private loadChartExParts(): readonly ChartExPart[] {
        if (this.cachedChartExParts !== undefined) {
            return this.cachedChartExParts;
        }
        const charts = this.relLoader.resolveChartExParts(this.loadDrawingVariant().drawing);
        this.cachedChartExParts = charts;
        return charts;
    }
}
