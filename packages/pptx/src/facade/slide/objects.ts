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
    DrawingTransform2D,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
    isOfficeRelType,
} from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import type {
    ConnectorObject,
    ContentPartObject,
    GraphicFrameObject,
    GroupShapeObject,
    PictureObject,
    Placeholder,
    ShapeObject,
    ShapeTreeObject,
} from '../../parts/common-slide/index.js';
import { FTable } from './table.js';

const chartExNamespaces = [
    DRAWINGML_CHART_EX_NS,
    'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex',
];
const transitionalNamespaces = new Set([
    ...chartExNamespaces,
    PRESENTATION_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_CHART_NS,
    OFFICE_REL_NS,
]);
const strictNamespaces = new Set([
    ...chartExNamespaces,
    PRESENTATION_STRICT_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DRAWINGML_CHART_STRICT_NS,
    OFFICE_REL_STRICT_NS,
]);

interface ObjectContext {
    readonly strict: boolean;
    readonly rawPart: Part;
    readonly loadChartEx: (rId: string) => ChartExPart;
    readonly loadChart: (rId: string) => ChartPart;
}

/** 展开兼容分支后的单个画布对象。 @public */
export type FSlideObject =
    | FShape
    | FPicture
    | FConnector
    | FGroupShape
    | FGraphicFrame
    | FContentPart;

abstract class VisualObject<
    T extends ShapeObject | PictureObject | ConnectorObject | GroupShapeObject | GraphicFrameObject,
> {
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly placeholder: Placeholder | undefined;

    constructor(readonly partModel: T) {
        this.id = partModel.cNvPr.id;
        this.name = partModel.cNvPr.name;
        this.hidden = partModel.cNvPr.hidden === true;
        this.placeholder = partModel.nvPr.ph;
    }
}

/** 幻灯片形状。 @public */
export class FShape extends VisualObject<ShapeObject> {
    readonly kind = 'shape' as const;
    readonly isTextBox: boolean;
    readonly transform: DrawingTransform2D | undefined;

    /** @internal */
    constructor(partModel: ShapeObject) {
        super(partModel);
        this.isTextBox = partModel.cNvSpPr.txBox === true;
        this.transform = partModel.spPr.xfrm;
    }

    /** 未声明 txBody 时返回 undefined。 */
    text(): string | undefined {
        const { txBody } = this.partModel;
        return txBody === undefined ? undefined : drawingTextBodyToPlainText(txBody);
    }
}

function imageRelationship(source: Part, id: string) {
    const rel = source.relationship(id);
    if (!rel || !isOfficeRelType(rel.type, 'image'))
        throw new PptxError(
            'INVALID_SLIDE',
            `Invalid image relationship ${JSON.stringify(id)} in ${source.path}`,
            { path: source.path },
        );
    return rel;
}

function internalTarget(source: Part, id: string): Part {
    const rel = source.relationship(id);
    const valid = rel !== undefined && rel.targetMode !== 'External';
    const target = valid ? source.resolveRel(id) : undefined;
    if (target !== undefined) return target;
    const path = valid ? (source.resolveRelTarget(id) ?? source.path) : source.path;
    throw new PptxError(
        'INVALID_SLIDE',
        `Cannot resolve internal relationship ${JSON.stringify(id)} from ${source.path}`,
        { path },
    );
}

/** 幻灯片图片。 @public */
export class FPicture extends VisualObject<PictureObject> {
    readonly kind = 'picture' as const;
    readonly transform: DrawingTransform2D | undefined;

    /** @internal */
    constructor(
        partModel: PictureObject,
        private readonly rawPart: Part,
    ) {
        super(partModel);
        this.transform = partModel.spPr.xfrm;
    }

    imagePart(): Part | undefined {
        const id = this.partModel.blipFill.blip?.embed;
        if (id === undefined) return undefined;
        imageRelationship(this.rawPart, id);
        return internalTarget(this.rawPart, id);
    }

    /** 外链保留原始目标，内链返回规范路径。 */
    imageLink(): string | undefined {
        const id = this.partModel.blipFill.blip?.link;
        if (id === undefined) return undefined;
        const rel = imageRelationship(this.rawPart, id);
        return rel.targetMode === 'External'
            ? rel.target
            : (this.rawPart.resolveRelTarget(id) ?? rel.target);
    }
}

/** 幻灯片连接符。 @public */
export class FConnector extends VisualObject<ConnectorObject> {
    readonly kind = 'connector' as const;
    readonly transform: DrawingTransform2D | undefined;

    /** @internal */
    constructor(partModel: ConnectorObject) {
        super(partModel);
        this.transform = partModel.spPr.xfrm;
    }
}

/** 幻灯片组合图形。 @public */
export class FGroupShape extends VisualObject<GroupShapeObject> {
    readonly kind = 'group' as const;
    readonly transform: DrawingGroupTransform2D | undefined;
    private cachedChildren: readonly FSlideObject[] | undefined;

    /** @internal */
    constructor(
        partModel: GroupShapeObject,
        private readonly context: ObjectContext,
    ) {
        super(partModel);
        this.transform = partModel.grpSpPr.xfrm;
    }

    /** 只展开当前层的兼容分支。 */
    children(): readonly FSlideObject[] {
        this.cachedChildren ??= wrapObjects(this.partModel.children, this.context);
        return this.cachedChildren;
    }
}

/** 幻灯片图形框架。 @public */
export class FGraphicFrame extends VisualObject<GraphicFrameObject> {
    readonly kind = 'graphicFrame' as const;
    readonly transform: DrawingTransform2D;
    readonly graphicUri: string;
    private cachedTable: FTable | undefined;

    /** @internal */
    constructor(
        partModel: GraphicFrameObject,
        private readonly loadChart: (rId: string) => ChartPart,
        private readonly loadChartEx: (rId: string) => ChartExPart,
    ) {
        super(partModel);
        this.transform = partModel.xfrm;
        this.graphicUri = partModel.graphic.uri;
    }

    /** 仅解引用标准图表，扩展图表与表格返回 undefined。 */
    chart(): ChartPart | undefined {
        const { chartRId } = this.partModel.graphic;
        return chartRId === undefined ? undefined : this.loadChart(chartRId);
    }

    /** 仅解引用扩展图表，标准图表与表格返回 undefined。 */
    chartEx(): ChartExPart | undefined {
        const { chartExRId } = this.partModel.graphic;
        return chartExRId === undefined ? undefined : this.loadChartEx(chartExRId);
    }

    /** 按需包装并缓存当前框架内的表格，未声明表格时返回 undefined。 */
    table(): FTable | undefined {
        const { table } = this.partModel.graphic;
        if (table === undefined) return undefined;
        this.cachedTable ??= new FTable(table);
        return this.cachedTable;
    }
}

/** 幻灯片内容部件引用。 @public */
export class FContentPart {
    readonly kind = 'contentPart' as const;
    readonly rId: string;

    /** @internal */
    constructor(
        readonly partModel: ContentPartObject,
        private readonly rawPart: Part,
    ) {
        this.rId = partModel.rId;
    }

    targetPart(): Part {
        return internalTarget(this.rawPart, this.rId);
    }
}

export function wrapObjects(
    objects: readonly ShapeTreeObject[],
    context: ObjectContext,
): readonly FSlideObject[] {
    const supported = context.strict ? strictNamespaces : transitionalNamespaces;
    const result: FSlideObject[] = [];
    function append(items: readonly ShapeTreeObject[]) {
        for (const item of items) {
            switch (item.type) {
                case 'alternateContent': {
                    const branch =
                        item.choices.find(
                            ({ requiresNamespaces }) =>
                                requiresNamespaces.length > 0 &&
                                requiresNamespaces.every((ns) => supported.has(ns)),
                        ) ?? item.fallback;
                    if (branch) append(branch.objects);
                    break;
                }
                case 'sp':
                    result.push(new FShape(item));
                    break;
                case 'pic':
                    result.push(new FPicture(item, context.rawPart));
                    break;
                case 'cxnSp':
                    result.push(new FConnector(item));
                    break;
                case 'grpSp':
                    result.push(new FGroupShape(item, context));
                    break;
                case 'graphicFrame':
                    result.push(new FGraphicFrame(item, context.loadChart, context.loadChartEx));
                    break;
                case 'contentPart':
                    result.push(new FContentPart(item, context.rawPart));
                    break;
            }
        }
    }
    append(objects);
    return result;
}
