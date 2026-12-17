import type { ChartExPart, ChartPart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import type { ChartsheetPart } from '../parts/chartsheet/index.js';
import type { DrawingPart } from '../parts/drawing/index.js';
import type { SheetState } from '../parts/workbook/index.js';

/**
 * 图表工作表及关联子 Part 的 1:1 OOXML Part Model 统一按需访问入口（挂载在 `cs.parts`）。
 * @public
 */
export interface ChartsheetParts {
    /** 当前图表工作表 `xl/chartsheets/sheet*.xml` 的忠实只读模型。 */
    readonly chartsheet: ChartsheetPart;
    /** 按需流式解析并缓存图表工作表关联的绘图 Part（`xl/drawings/drawing*.xml`）。 */
    drawing(): DrawingPart;
    /** 按锚点顺序按需流式解析并缓存当前图表工作表绘图内各分支引用的普通图表 Part（`xl/charts/chart*.xml`）。 */
    charts(): readonly ChartPart[];
    /** 按锚点和各分支声明顺序读取 ChartEx 部件，保留重复引用。 */
    chartEx(): readonly ChartExPart[];
}

/**
 * 电子表格中的单张独立图表工作表高层门面；内部封装忠实 Part Model `ChartsheetPart`，
 * 通过 `cs.parts` 与 `FWorkbook.parts` / `FWorksheet.parts` 保持完全对称的下钻结构。
 * @public
 */
export class FChartsheet {
    private readonly resolveDrawing: (ownerRawPart: Part, rId: string) => DrawingPart;
    private readonly getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[];
    private readonly getChartExParts: (drawing: DrawingPart) => readonly ChartExPart[];
    private cachedDrawingPart: DrawingPart | undefined;
    private cachedChartParts: readonly ChartPart[] | undefined;
    private cachedChartExParts: readonly ChartExPart[] | undefined;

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
        resolveDrawing: (ownerRawPart: Part, rId: string) => DrawingPart,
        getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[],
        getChartExParts: (drawing: DrawingPart) => readonly ChartExPart[],
    ) {
        this.tabIndex = tabIndex;
        this.name = name;
        this.sheetId = sheetId;
        this.state = state;
        this.path = part.path;
        this.rawPart = part.rawPart;
        this.resolveDrawing = resolveDrawing;
        this.getDrawingChartParts = getDrawingChartParts;
        this.getChartExParts = getChartExParts;
        this.parts = {
            chartsheet: part,
            drawing: () => this.loadDrawingPart(),
            charts: () => this.loadChartParts(),
            chartEx: () => this.loadChartExParts(),
        };
    }

    /** 首次调用时按需解析并缓存图表工作表底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.parts.chartsheet.xmlDocument();
    }

    private loadDrawingPart(): DrawingPart {
        if (this.cachedDrawingPart !== undefined) {
            return this.cachedDrawingPart;
        }
        const parsed = this.resolveDrawing(this.rawPart, this.parts.chartsheet.drawing.rId);
        this.cachedDrawingPart = parsed;
        return parsed;
    }

    private loadChartParts(): readonly ChartPart[] {
        if (this.cachedChartParts !== undefined) {
            return this.cachedChartParts;
        }
        const charts = this.getDrawingChartParts(this.loadDrawingPart());
        this.cachedChartParts = charts;
        return charts;
    }

    private loadChartExParts(): readonly ChartExPart[] {
        if (this.cachedChartExParts !== undefined) {
            return this.cachedChartExParts;
        }
        const charts = this.getChartExParts(this.loadDrawingPart());
        this.cachedChartExParts = charts;
        return charts;
    }
}
