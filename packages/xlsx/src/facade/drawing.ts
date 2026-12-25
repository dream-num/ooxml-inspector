import {
    DRAWINGML_CHART_EX_NS,
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    drawingTextBodyToPlainText,
} from '@ooxml-inspector/drawingml';
import type {
    ChartExPart,
    ChartPart,
    DrawingGroupTransform2D,
    DrawingPoint2D,
    DrawingSize2D,
    DrawingTransform2D,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS, isOfficeRelType } from '../common/namespace.js';
import { XlsxError } from '../errors.js';
import { SLICER_NS, TIMESLICER_NS, XDR_NS, XDR_STRICT_NS } from '../parts/drawing/index.js';
import type {
    DrawingAnchor,
    DrawingAnchorEntry,
    DrawingClientData,
    DrawingConnectorObject,
    DrawingContentPartObject,
    DrawingEditAs,
    DrawingGraphicFrameObject,
    DrawingGroupShapeObject,
    DrawingMarker,
    DrawingObject,
    DrawingPart,
    DrawingPictureObject,
    DrawingShapeObject,
} from '../parts/drawing/index.js';

const EXTENSION_NAMESPACES = [
    // ChartEx 载荷及 Choice 的 Requires 命名空间
    DRAWINGML_CHART_EX_NS,
    'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex',
    'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex',
    'http://schemas.microsoft.com/office/drawing/2016/5/10/chartex',
    'http://schemas.microsoft.com/office/drawing/2016/5/13/chartex',
    // 已建模的时间线图框载荷（tsle）
    TIMESLICER_NS,
    // 切片器载荷、规范声明 URI 及表格切片器 Requires（sle15）
    SLICER_NS,
    'http://schemas.microsoft.com/office/drawingml/2010/slicer',
    'http://schemas.microsoft.com/office/drawing/2012/slicer',
    // DrawingML 2010（a14：复选框锚点与透视表切片器 Requires）
    'http://schemas.microsoft.com/office/drawing/2010/main',
] as const;

const TRANSITIONAL_NAMESPACES = new Set<string>([
    XDR_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_CHART_NS,
    OFFICE_REL_NS,
    ...EXTENSION_NAMESPACES,
]);

const STRICT_NAMESPACES = new Set<string>([
    XDR_STRICT_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DRAWINGML_CHART_STRICT_NS,
    OFFICE_REL_STRICT_NS,
    ...EXTENSION_NAMESPACES,
]);

interface DrawingObjectContext {
    readonly supported: ReadonlySet<string>;
    readonly rawPart: Part;
    readonly loadChart: (rId: string) => ChartPart;
    readonly loadChartEx: (rId: string) => ChartExPart;
}

/**
 * 锚点客户端行为的语义视图（按 ECMA-376 Part 1 §20.5.2.3 补全默认值）。
 * @public
 */
export interface FDrawingClientData {
    /** 省略时默认 `true`。 */
    readonly fLocksWithSheet: boolean;
    /** 省略时默认 `true`。 */
    readonly fPrintsWithSheet: boolean;
    readonly partModel: DrawingClientData;
}

/**
 * 顶层绘图对象所属锚点的只读语义元数据（组合内子对象的 `anchor` 为 `undefined`）。
 * @public
 */
export type FDrawingAnchor =
    | {
          readonly type: 'twoCellAnchor';
          /** 省略时按 ECMA-376 Part 1 §20.5.2.33 补全默认值 `'twoCell'`。 */
          readonly editAs: DrawingEditAs;
          /** 原始 0-based 起始单元格与 EMU 偏移。 */
          readonly from: DrawingMarker;
          /** 原始 0-based 结束单元格与 EMU 偏移。 */
          readonly to: DrawingMarker;
          readonly clientData: FDrawingClientData;
          readonly partModel: Extract<DrawingAnchor, { readonly type: 'twoCellAnchor' }>;
      }
    | {
          readonly type: 'oneCellAnchor';
          readonly from: DrawingMarker;
          readonly ext: DrawingSize2D;
          readonly clientData: FDrawingClientData;
          readonly partModel: Extract<DrawingAnchor, { readonly type: 'oneCellAnchor' }>;
      }
    | {
          readonly type: 'absoluteAnchor';
          readonly pos: DrawingPoint2D;
          readonly ext: DrawingSize2D;
          readonly clientData: FDrawingClientData;
          readonly partModel: Extract<DrawingAnchor, { readonly type: 'absoluteAnchor' }>;
      };

/**
 * 展开 MCE 兼容分支后的单个工作表/图表工作表绘图对象。
 * @public
 */
export type FDrawingObject =
    | FDrawingShape
    | FDrawingPicture
    | FDrawingConnector
    | FDrawingGroupShape
    | FDrawingGraphicFrame
    | FDrawingContentPart;

abstract class VisualDrawingObject<
    T extends
        | DrawingShapeObject
        | DrawingPictureObject
        | DrawingConnectorObject
        | DrawingGroupShapeObject
        | DrawingGraphicFrameObject,
> {
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly anchor: FDrawingAnchor | undefined;
    readonly partModel: T;

    constructor(partModel: T, anchor: FDrawingAnchor | undefined) {
        this.partModel = partModel;
        this.anchor = anchor;
        this.id = partModel.cNvPr.id;
        this.name = partModel.cNvPr.name;
        this.hidden = partModel.cNvPr.hidden === true;
    }
}

/**
 * 绘图形状对象门面（`<xdr:sp>`）。
 * @public
 */
export class FDrawingShape extends VisualDrawingObject<DrawingShapeObject> {
    readonly kind = 'shape' as const;
    readonly isTextBox: boolean;
    readonly transform: DrawingTransform2D | undefined;

    /** @internal */
    constructor(partModel: DrawingShapeObject, anchor: FDrawingAnchor | undefined) {
        super(partModel, anchor);
        this.isTextBox = partModel.cNvSpPr.txBox === true;
        this.transform = partModel.spPr.xfrm;
    }

    /** 有 `txBody` 时经 `drawingTextBodyToPlainText` 返回纯文本；无 `txBody` 时返回 `undefined`。 */
    text(): string | undefined {
        const { txBody } = this.partModel;
        return txBody === undefined ? undefined : drawingTextBodyToPlainText(txBody);
    }
}

function imageRelationship(source: Part, id: string) {
    const rel = source.relationship(id);
    if (!rel || !isOfficeRelType(rel.type, 'image')) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `Invalid image relationship ${JSON.stringify(id)} in ${source.path}`,
            { path: source.path },
        );
    }
    return rel;
}

function internalTarget(source: Part, id: string): Part {
    const rel = source.relationship(id);
    const valid = rel !== undefined && rel.targetMode !== 'External';
    const target = valid ? source.resolveRel(id) : undefined;
    if (target !== undefined) return target;
    const path = valid ? (source.resolveRelTarget(id) ?? source.path) : source.path;
    throw new XlsxError(
        'INVALID_DRAWING',
        `Cannot resolve internal relationship ${JSON.stringify(id)} from ${source.path}`,
        { path },
    );
}

/**
 * 绘图图片对象门面（`<xdr:pic>`）。
 * @public
 */
export class FDrawingPicture extends VisualDrawingObject<DrawingPictureObject> {
    readonly kind = 'picture' as const;
    readonly transform: DrawingTransform2D | undefined;
    private readonly rawPart: Part;

    /** @internal */
    constructor(
        partModel: DrawingPictureObject,
        anchor: FDrawingAnchor | undefined,
        rawPart: Part,
    ) {
        super(partModel, anchor);
        this.transform = partModel.spPr.xfrm;
        this.rawPart = rawPart;
    }

    /** 经 `blipFill.blip.embed` 解引用内部图片 Part；未声明 `embed` 时返回 `undefined`。 */
    imagePart(): Part | undefined {
        const id = this.partModel.blipFill.blip?.embed;
        if (id === undefined) return undefined;
        imageRelationship(this.rawPart, id);
        return internalTarget(this.rawPart, id);
    }

    /** 经 `blipFill.blip.link` 读取关系目标（外链保留原始 `target`，内链返回规范路径）；未声明 `link` 时返回 `undefined`。 */
    imageLink(): string | undefined {
        const id = this.partModel.blipFill.blip?.link;
        if (id === undefined) return undefined;
        const rel = imageRelationship(this.rawPart, id);
        return rel.targetMode === 'External'
            ? rel.target
            : (this.rawPart.resolveRelTarget(id) ?? rel.target);
    }
}

/**
 * 绘图连接线对象门面（`<xdr:cxnSp>`）。
 * @public
 */
export class FDrawingConnector extends VisualDrawingObject<DrawingConnectorObject> {
    readonly kind = 'connector' as const;
    readonly transform: DrawingTransform2D | undefined;

    /** @internal */
    constructor(partModel: DrawingConnectorObject, anchor: FDrawingAnchor | undefined) {
        super(partModel, anchor);
        this.transform = partModel.spPr.xfrm;
    }
}

/**
 * 绘图组合图形对象门面（`<xdr:grpSp>`）。
 * @public
 */
export class FDrawingGroupShape extends VisualDrawingObject<DrawingGroupShapeObject> {
    readonly kind = 'group' as const;
    readonly transform: DrawingGroupTransform2D | undefined;
    private readonly context: DrawingObjectContext;
    private cachedChildren: readonly FDrawingObject[] | undefined;

    /** @internal */
    constructor(
        partModel: DrawingGroupShapeObject,
        anchor: FDrawingAnchor | undefined,
        context: DrawingObjectContext,
    ) {
        super(partModel, anchor);
        this.transform = partModel.grpSpPr.xfrm;
        this.context = context;
    }

    /** 按声明顺序返回直接子对象（展开组内 MCE，保留嵌套组合层级；子对象 `anchor` 为 `undefined`）。 */
    children(): readonly FDrawingObject[] {
        this.cachedChildren ??= wrapObjects(this.partModel.children, undefined, this.context);
        return this.cachedChildren;
    }
}

/**
 * 绘图图形框架对象门面（`<xdr:graphicFrame>`，承载普通图表、ChartEx 或切片器等）。
 * @public
 */
export class FDrawingGraphicFrame extends VisualDrawingObject<DrawingGraphicFrameObject> {
    readonly kind = 'graphicFrame' as const;
    readonly transform: DrawingTransform2D;
    readonly graphicUri: string;
    private readonly loadChart: (rId: string) => ChartPart;
    private readonly loadChartEx: (rId: string) => ChartExPart;

    /** @internal */
    constructor(
        partModel: DrawingGraphicFrameObject,
        anchor: FDrawingAnchor | undefined,
        loadChart: (rId: string) => ChartPart,
        loadChartEx: (rId: string) => ChartExPart,
    ) {
        super(partModel, anchor);
        this.transform = partModel.xfrm;
        this.graphicUri = partModel.graphic.uri;
        this.loadChart = loadChart;
        this.loadChartEx = loadChartEx;
    }

    /** 有 `graphic.chartRId` 时复用工作簿规范路径缓存返回 `ChartPart`；否则返回 `undefined`。 */
    chart(): ChartPart | undefined {
        const { chartRId } = this.partModel.graphic;
        return chartRId === undefined ? undefined : this.loadChart(chartRId);
    }

    /** 有 `graphic.chartExRId` 时复用工作簿规范路径缓存返回 `ChartExPart`；否则返回 `undefined`。 */
    chartEx(): ChartExPart | undefined {
        const { chartExRId } = this.partModel.graphic;
        return chartExRId === undefined ? undefined : this.loadChartEx(chartExRId);
    }
}

/**
 * 外部内容部件引用对象门面（`<xdr:contentPart>`）。
 * @public
 */
export class FDrawingContentPart {
    readonly kind = 'contentPart' as const;
    readonly rId: string;
    readonly anchor: FDrawingAnchor | undefined;
    readonly partModel: DrawingContentPartObject;
    private readonly rawPart: Part;

    /** @internal */
    constructor(
        partModel: DrawingContentPartObject,
        anchor: FDrawingAnchor | undefined,
        rawPart: Part,
    ) {
        this.partModel = partModel;
        this.anchor = anchor;
        this.rId = partModel.rId;
        this.rawPart = rawPart;
    }

    /** 按 `rId` 解引用内部目标 `Part`。 */
    targetPart(): Part {
        return internalTarget(this.rawPart, this.rId);
    }
}

function wrapClientData(clientData: DrawingClientData): FDrawingClientData {
    return {
        fLocksWithSheet: clientData.fLocksWithSheet ?? true,
        fPrintsWithSheet: clientData.fPrintsWithSheet ?? true,
        partModel: clientData,
    };
}

function wrapAnchor(anchor: DrawingAnchor): FDrawingAnchor {
    const clientData = wrapClientData(anchor.clientData);
    switch (anchor.type) {
        case 'twoCellAnchor':
            return {
                type: 'twoCellAnchor',
                editAs: anchor.editAs ?? 'twoCell',
                from: anchor.from,
                to: anchor.to,
                clientData,
                partModel: anchor,
            };
        case 'oneCellAnchor':
            return {
                type: 'oneCellAnchor',
                from: anchor.from,
                ext: anchor.ext,
                clientData,
                partModel: anchor,
            };
        case 'absoluteAnchor':
            return {
                type: 'absoluteAnchor',
                pos: anchor.pos,
                ext: anchor.ext,
                clientData,
                partModel: anchor,
            };
    }
}

function selectBranch<T extends { readonly requiresNamespaces: readonly string[] }, F>(
    choices: readonly T[],
    fallback: F | undefined,
    supported: ReadonlySet<string>,
): T | F | undefined {
    return (
        choices.find(
            ({ requiresNamespaces }) =>
                requiresNamespaces.length > 0 &&
                requiresNamespaces.every((ns) => supported.has(ns)),
        ) ?? fallback
    );
}

function appendObject(
    item: DrawingObject,
    anchor: FDrawingAnchor | undefined,
    context: DrawingObjectContext,
    out: FDrawingObject[],
): void {
    switch (item.type) {
        case 'alternateContent': {
            const branch = selectBranch(item.choices, item.fallback, context.supported);
            if (branch) {
                for (const child of branch.objects) {
                    appendObject(child, anchor, context, out);
                }
            }
            break;
        }
        case 'sp':
            out.push(new FDrawingShape(item, anchor));
            break;
        case 'pic':
            out.push(new FDrawingPicture(item, anchor, context.rawPart));
            break;
        case 'cxnSp':
            out.push(new FDrawingConnector(item, anchor));
            break;
        case 'grpSp':
            out.push(new FDrawingGroupShape(item, anchor, context));
            break;
        case 'graphicFrame':
            out.push(
                new FDrawingGraphicFrame(item, anchor, context.loadChart, context.loadChartEx),
            );
            break;
        case 'contentPart':
            out.push(new FDrawingContentPart(item, anchor, context.rawPart));
            break;
    }
}

function wrapObjects(
    objects: readonly DrawingObject[],
    anchor: FDrawingAnchor | undefined,
    context: DrawingObjectContext,
): readonly FDrawingObject[] {
    const out: FDrawingObject[] = [];
    for (const item of objects) {
        appendObject(item, anchor, context, out);
    }
    return out;
}

function appendAnchorEntries(
    entries: readonly DrawingAnchorEntry[],
    context: DrawingObjectContext,
    out: FDrawingObject[],
): void {
    for (const entry of entries) {
        if (entry.type === 'alternateContent') {
            const branch = selectBranch(entry.choices, entry.fallback, context.supported);
            if (branch) {
                appendAnchorEntries(branch.anchors, context, out);
            }
        } else {
            appendObject(entry.object, wrapAnchor(entry), context, out);
        }
    }
}

/**
 * 展开整份 `DrawingPart` 的顶层锚点与对象位 MCE，产出按文档顺序排列的顶层 {@link FDrawingObject}。
 * @internal
 */
export function wrapDrawingObjects(
    drawing: DrawingPart,
    strict: boolean,
    loadChart: (rId: string) => ChartPart,
    loadChartEx: (rId: string) => ChartExPart,
): readonly FDrawingObject[] {
    const context: DrawingObjectContext = {
        supported: strict ? STRICT_NAMESPACES : TRANSITIONAL_NAMESPACES,
        rawPart: drawing.rawPart,
        loadChart,
        loadChartEx,
    };
    const out: FDrawingObject[] = [];
    appendAnchorEntries(drawing.anchors, context, out);
    return out;
}
