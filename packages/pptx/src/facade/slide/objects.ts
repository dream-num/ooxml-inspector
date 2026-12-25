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
import {
    type FHyperlink,
    type FTextHyperlink,
    collectTextHyperlinks,
    resolveHyperlink,
} from './hyperlink.js';
import type { FSlide } from './index.js';
import { FTable } from './table.js';

const chartExNamespaces = [
    DRAWINGML_CHART_EX_NS,
    'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex',
    'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex',
    'http://schemas.microsoft.com/office/drawing/2016/5/10/chartex',
    'http://schemas.microsoft.com/office/drawing/2016/5/13/chartex',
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

export interface ObjectContext {
    readonly errorCode:
        | 'INVALID_SLIDE'
        | 'INVALID_SLIDE_LAYOUT'
        | 'INVALID_SLIDE_MASTER'
        | 'INVALID_NOTES_SLIDE';
    readonly strict: boolean;
    readonly rawPart: Part;
    readonly slideByPath: (path: string) => FSlide | undefined;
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

    readonly #context: ObjectContext;
    #cachedClick: FHyperlink | undefined;
    #cachedHover: FHyperlink | undefined;

    constructor(
        readonly partModel: T,
        context: ObjectContext,
    ) {
        this.#context = context;
        this.id = partModel.cNvPr.id;
        this.name = partModel.cNvPr.name;
        this.hidden = partModel.cNvPr.hidden === true;
        this.placeholder = partModel.nvPr.ph;
    }

    protected get context(): ObjectContext {
        return this.#context;
    }

    /** 按宿主画布的关系读取点击链接或动作，未声明时返回 undefined。 */
    hlinkClick(): FHyperlink | undefined {
        const { hlinkClick } = this.partModel.cNvPr;
        if (!hlinkClick) return undefined;
        this.#cachedClick ??= resolveHyperlink(hlinkClick, this.#context);
        return this.#cachedClick;
    }

    /** 按宿主画布的关系读取悬停链接或动作，未声明时返回 undefined。 */
    hlinkHover(): FHyperlink | undefined {
        const { hlinkHover } = this.partModel.cNvPr;
        if (!hlinkHover) return undefined;
        this.#cachedHover ??= resolveHyperlink(hlinkHover, this.#context);
        return this.#cachedHover;
    }
}

/** 画布形状。 @public */
export class FShape extends VisualObject<ShapeObject> {
    readonly kind = 'shape' as const;
    readonly isTextBox: boolean;
    readonly transform: DrawingTransform2D | undefined;
    #cachedTextHyperlinks: readonly FTextHyperlink[] | undefined;

    /** @internal */
    constructor(partModel: ShapeObject, context: ObjectContext) {
        super(partModel, context);
        this.isTextBox = partModel.cNvSpPr.txBox === true;
        this.transform = partModel.spPr.xfrm;
    }

    /** 未声明 txBody 时返回 undefined。 */
    text(): string | undefined {
        const { txBody } = this.partModel;
        return txBody === undefined ? undefined : drawingTextBodyToPlainText(txBody);
    }

    /** 按片段顺序返回直接声明的文本链接，同一片段先点击后悬停。无链接时返回空数组。 */
    textHyperlinks(): readonly FTextHyperlink[] {
        this.#cachedTextHyperlinks ??= collectTextHyperlinks(this.partModel.txBody, this.context);
        return this.#cachedTextHyperlinks;
    }
}

function imageRelationship({ rawPart: source, errorCode }: ObjectContext, id: string) {
    const rel = source.relationship(id);
    if (!rel || !isOfficeRelType(rel.type, 'image'))
        throw new PptxError(
            errorCode,
            `Invalid image relationship ${JSON.stringify(id)} in ${source.path}`,
            { path: source.path },
        );
    return rel;
}

function internalTarget({ rawPart: source, errorCode }: ObjectContext, id: string): Part {
    const rel = source.relationship(id);
    const valid = rel !== undefined && rel.targetMode !== 'External';
    const target = valid ? source.resolveRel(id) : undefined;
    if (target !== undefined) return target;
    const path = valid ? (source.resolveRelTarget(id) ?? source.path) : source.path;
    throw new PptxError(
        errorCode,
        `Cannot resolve internal relationship ${JSON.stringify(id)} from ${source.path}`,
        { path },
    );
}

/** 画布图片。 @public */
export class FPicture extends VisualObject<PictureObject> {
    readonly kind = 'picture' as const;
    readonly transform: DrawingTransform2D | undefined;

    /** @internal */
    constructor(partModel: PictureObject, context: ObjectContext) {
        super(partModel, context);
        this.transform = partModel.spPr.xfrm;
    }

    imagePart(): Part | undefined {
        const id = this.partModel.blipFill.blip?.embed;
        if (id === undefined) return undefined;
        imageRelationship(this.context, id);
        return internalTarget(this.context, id);
    }

    /** 外链保留原始目标，内链返回规范路径。 */
    imageLink(): string | undefined {
        const id = this.partModel.blipFill.blip?.link;
        if (id === undefined) return undefined;
        const rel = imageRelationship(this.context, id);
        return rel.targetMode === 'External'
            ? rel.target
            : (this.context.rawPart.resolveRelTarget(id) ?? rel.target);
    }
}

/** 画布连接符。 @public */
export class FConnector extends VisualObject<ConnectorObject> {
    readonly kind = 'connector' as const;
    readonly transform: DrawingTransform2D | undefined;

    /** @internal */
    constructor(partModel: ConnectorObject, context: ObjectContext) {
        super(partModel, context);
        this.transform = partModel.spPr.xfrm;
    }
}

/** 画布组合图形。 @public */
export class FGroupShape extends VisualObject<GroupShapeObject> {
    readonly kind = 'group' as const;
    readonly transform: DrawingGroupTransform2D | undefined;
    private cachedChildren: readonly FSlideObject[] | undefined;

    /** @internal */
    constructor(partModel: GroupShapeObject, context: ObjectContext) {
        super(partModel, context);
        this.transform = partModel.grpSpPr.xfrm;
    }

    /** 只展开当前层的兼容分支。 */
    children(): readonly FSlideObject[] {
        this.cachedChildren ??= wrapObjects(this.partModel.children, this.context);
        return this.cachedChildren;
    }
}

/** 画布图形框架。 @public */
export class FGraphicFrame extends VisualObject<GraphicFrameObject> {
    readonly kind = 'graphicFrame' as const;
    readonly transform: DrawingTransform2D;
    readonly graphicUri: string;
    private cachedTable: FTable | undefined;

    /** @internal */
    constructor(partModel: GraphicFrameObject, context: ObjectContext) {
        super(partModel, context);
        this.transform = partModel.xfrm;
        this.graphicUri = partModel.graphic.uri;
    }

    /** 仅解引用标准图表，扩展图表与表格返回 undefined。 */
    chart(): ChartPart | undefined {
        const { chartRId } = this.partModel.graphic;
        return chartRId === undefined ? undefined : this.context.loadChart(chartRId);
    }

    /** 仅解引用扩展图表，标准图表与表格返回 undefined。 */
    chartEx(): ChartExPart | undefined {
        const { chartExRId } = this.partModel.graphic;
        return chartExRId === undefined ? undefined : this.context.loadChartEx(chartExRId);
    }

    /** 按需包装并缓存当前框架内的表格，未声明表格时返回 undefined。 */
    table(): FTable | undefined {
        const { table } = this.partModel.graphic;
        if (table === undefined) return undefined;
        this.cachedTable ??= new FTable(table, this.context);
        return this.cachedTable;
    }
}

/** 画布内容部件引用。 @public */
export class FContentPart {
    readonly kind = 'contentPart' as const;
    readonly rId: string;

    /** @internal */
    constructor(
        readonly partModel: ContentPartObject,
        private readonly context: ObjectContext,
    ) {
        this.rId = partModel.rId;
    }

    targetPart(): Part {
        return internalTarget(this.context, this.rId);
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
                    result.push(new FShape(item, context));
                    break;
                case 'pic':
                    result.push(new FPicture(item, context));
                    break;
                case 'cxnSp':
                    result.push(new FConnector(item, context));
                    break;
                case 'grpSp':
                    result.push(new FGroupShape(item, context));
                    break;
                case 'graphicFrame':
                    result.push(new FGraphicFrame(item, context));
                    break;
                case 'contentPart':
                    result.push(new FContentPart(item, context));
                    break;
            }
        }
    }
    append(objects);
    return result;
}
