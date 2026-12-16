import type { ChartPart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import type { ChartsheetPart } from '../parts/chartsheet/index.js';
import type { DrawingPart } from '../parts/drawing/index.js';
import type { SheetState } from '../parts/workbook/index.js';

/**
 * 电子表格中的单张独立图表工作表高层门面；内部封装忠实 Part Model `ChartsheetPart`，
 * 提供与 `FWorksheet` 对称的 `drawingPart()` / `chartParts()` / `xmlDocument()` 访问接口。
 * @public
 */
export class FChartsheet {
    private readonly resolveDrawing: (ownerRawPart: Part, rId: string) => DrawingPart;
    private readonly getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[];
    private cachedDrawingPart: DrawingPart | undefined;
    private cachedChartParts: readonly ChartPart[] | undefined;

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
    /** 对应的忠实图表工作表 Part Model。 */
    readonly part: ChartsheetPart;

    /** @internal */
    constructor(
        tabIndex: number,
        name: string,
        sheetId: number,
        state: SheetState,
        part: ChartsheetPart,
        resolveDrawing: (ownerRawPart: Part, rId: string) => DrawingPart,
        getDrawingChartParts: (drawing: DrawingPart) => readonly ChartPart[],
    ) {
        this.tabIndex = tabIndex;
        this.name = name;
        this.sheetId = sheetId;
        this.state = state;
        this.path = part.path;
        this.rawPart = part.rawPart;
        this.part = part;
        this.resolveDrawing = resolveDrawing;
        this.getDrawingChartParts = getDrawingChartParts;
    }

    /** 首次调用时按需解析并缓存图表工作表底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.part.xmlDocument();
    }

    /** 按需流式解析并缓存图表工作表关联的绘图 Part（`xl/drawings/drawing*.xml`）。 */
    drawingPart(): DrawingPart {
        if (this.cachedDrawingPart !== undefined) {
            return this.cachedDrawingPart;
        }
        const parsed = this.resolveDrawing(this.rawPart, this.part.drawing.rId);
        this.cachedDrawingPart = parsed;
        return parsed;
    }

    /** 按锚点顺序按需流式解析并缓存当前图表工作表绘图内引用的全部图表 Part（`xl/charts/chart*.xml`）。 */
    chartParts(): readonly ChartPart[] {
        if (this.cachedChartParts !== undefined) {
            return this.cachedChartParts;
        }
        const charts = this.getDrawingChartParts(this.drawingPart());
        this.cachedChartParts = charts;
        return charts;
    }
}
