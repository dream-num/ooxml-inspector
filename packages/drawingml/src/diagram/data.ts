import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { type DrawingExtension, readDrawingExtLst } from '../common/ext-lst.js';
import { type DrawingMlPartModel, createDrawingMlPartBase } from '../common/namespace.js';
import { trimXmlWs } from '../common/values.js';
import { type DrawingEffectList, readDrawingEffectList } from '../main/effects.js';
import {
    type DrawingFill,
    type DrawingLineProperties,
    type DrawingShapeProperties,
    isDrawingFillTag,
    readDrawingFill,
    readDrawingLineProperties,
    readDrawingShapeProperties,
} from '../main/shape-props.js';
import { type DrawingTextBody, readDrawingTextBody } from '../main/text-body.js';
import { DIAGRAM_DRAWING_NS, DiagramContext } from './context.js';
import {
    type DiagramModelId,
    type DiagramPointProperties,
    modelId,
    readPointProperties,
} from './properties.js';

const pointTypes = ['node', 'asst', 'doc', 'pres', 'parTrans', 'sibTrans'] as const;
const connectionTypes = ['parOf', 'presOf', 'presParOf', 'unknownRelationship'] as const;

/** 图示点，包括数据点、过渡点与展示点。 @public */
export interface DiagramPoint {
    readonly modelId: DiagramModelId;
    readonly type: (typeof pointTypes)[number] | undefined;
    readonly cxnId: DiagramModelId | undefined;
    readonly prSet: DiagramPointProperties | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly t: DrawingTextBody | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 图示连接，端点与过渡点仅保留标识符。 @public */
export interface DiagramConnection {
    readonly modelId: DiagramModelId;
    readonly type: (typeof connectionTypes)[number] | undefined;
    readonly srcId: DiagramModelId;
    readonly destId: DiagramModelId;
    readonly srcOrd: number;
    readonly destOrd: number;
    readonly parTransId: DiagramModelId | undefined;
    readonly sibTransId: DiagramModelId | undefined;
    readonly presId: string | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 图示绘图缓存关系。relId 相对于引用此数据的图示宿主。 @public */
export interface DiagramDataModelExtension {
    readonly type: 'dataModelExt';
    readonly uri: string;
    readonly relId: string;
    readonly minVer: string;
}

function dataExtensions(ctx: DiagramContext) {
    return readDrawingExtLst<DiagramDataModelExtension>(
        ctx.r,
        ctx.main,
        true,
        'INVALID_DRAWING',
        ctx.path,
        (uri) => {
            if (uri !== DIAGRAM_DRAWING_NS) return undefined;
            let entry: DiagramDataModelExtension | undefined;
            ctx.r.readChildren((child) => {
                if (
                    entry ||
                    child.namespace !== DIAGRAM_DRAWING_NS ||
                    child.name !== 'dataModelExt'
                )
                    ctx.fail('Expected a single <dsp:dataModelExt> in <a:ext>');
                // PowerPoint 对缺少任一属性的独立图示数据提示修复，但接受显式空值。
                entry = {
                    type: 'dataModelExt',
                    uri,
                    relId: ctx.required(child.attr('relId'), 'dsp:dataModelExt/@relId'),
                    minVer: trimXmlWs(
                        ctx.required(child.attr('minVer'), 'dsp:dataModelExt/@minVer'),
                    ),
                };
                ctx.r.readChildren((nested) => {
                    if (
                        nested.namespace === DIAGRAM_DRAWING_NS ||
                        nested.namespace === ctx.main ||
                        nested.namespace === ctx.ns
                    )
                        ctx.fail('Unexpected child of <dsp:dataModelExt>');
                });
            });
            return ctx.required(entry, '<dsp:dataModelExt>');
        },
        ctx.ns,
    );
}

/** 图示数据模型，保留源文件列表顺序。 @public */
export interface DiagramDataModel {
    readonly ptLst: readonly DiagramPoint[];
    readonly cxnLst: readonly DiagramConnection[] | undefined;
    readonly bg:
        | {
              readonly fill: DrawingFill | undefined;
              readonly effectLst: DrawingEffectList | undefined;
          }
        | undefined;
    readonly whole:
        | {
              readonly ln: DrawingLineProperties | undefined;
              readonly effectLst: DrawingEffectList | undefined;
          }
        | undefined;
    readonly extLst: readonly (DrawingExtension | DiagramDataModelExtension)[] | undefined;
}

/** 图示数据 Part（dgm:dataModel）。 @public */
export interface DiagramDataPart extends DrawingMlPartModel, DiagramDataModel {}

function readPoint(ctx: DiagramContext, tag: XmlStartTag): DiagramPoint {
    const id = ctx.required(modelId(ctx, tag, 'modelId'), 'pt/@modelId');
    const type = ctx.token(tag, 'type', pointTypes);
    const cxnId = modelId(ctx, tag, 'cxnId');
    let prSet: DiagramPointProperties | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let t: DrawingTextBody | undefined;
    let extLst: DiagramPoint['extLst'];
    ctx.sequence(['prSet', 'spPr', 't', 'extLst'], (child) => {
        switch (child.name) {
            case 'prSet':
                prSet = readPointProperties(ctx, child);
                break;
            case 'spPr':
                spPr = readDrawingShapeProperties(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx);
                break;
            case 't':
                t = readDrawingTextBody(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path);
                break;
            case 'extLst':
                extLst = ctx.extensions();
                break;
        }
    });
    return { modelId: id, type, cxnId, prSet, spPr, t, extLst };
}

function readConnection(ctx: DiagramContext, tag: XmlStartTag): DiagramConnection {
    const attrs = {
        modelId: ctx.required(modelId(ctx, tag, 'modelId'), 'cxn/@modelId'),
        type: ctx.token(tag, 'type', connectionTypes),
        srcId: ctx.required(modelId(ctx, tag, 'srcId'), 'cxn/@srcId'),
        destId: ctx.required(modelId(ctx, tag, 'destId'), 'cxn/@destId'),
        srcOrd: ctx.uint(tag, 'srcOrd'),
        destOrd: ctx.uint(tag, 'destOrd'),
        parTransId: modelId(ctx, tag, 'parTransId'),
        sibTransId: modelId(ctx, tag, 'sibTransId'),
        presId: tag.attr('presId'),
    };
    let extLst: DiagramConnection['extLst'];
    ctx.sequence(['extLst'], () => {
        extLst = ctx.extensions();
    });
    return { ...attrs, extLst };
}

function readEntries<T extends DiagramPoint | DiagramConnection>(
    ctx: DiagramContext,
    name: string,
    read: (ctx: DiagramContext, tag: XmlStartTag) => T,
) {
    const ids = new Set<DiagramModelId>();
    return ctx.readList(name, (tag) => {
        const entry = read(ctx, tag);
        if (ids.has(entry.modelId)) ctx.fail(`Duplicate ${name}/@modelId: ${entry.modelId}`);
        ids.add(entry.modelId);
        return entry;
    });
}

function readFormatting(ctx: DiagramContext, kind: 'bg' | 'whole') {
    let fill: DrawingFill | undefined;
    let ln: DrawingLineProperties | undefined;
    let effectLst: DrawingEffectList | undefined;
    let effect = false;
    ctx.r.readChildren((child) => {
        if (child.namespace !== ctx.main && child.namespace !== ctx.ns) return;
        if (child.namespace === ctx.main && !effect) {
            if (kind === 'bg' && !fill && isDrawingFillTag(child, ctx.main)) {
                fill = readDrawingFill(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx.path);
                return;
            }
            if (kind === 'whole' && !ln && child.name === 'ln') {
                ln = readDrawingLineProperties(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx.path);
                return;
            }
            if (child.name === 'effectLst' || child.name === 'effectDag') {
                effect = true;
                if (child.name === 'effectLst')
                    effectLst = readDrawingEffectList(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path);
                return;
            }
        }
        ctx.fail(`Unexpected <${child.name}> in <dgm:${kind}>`);
    });
    return { fill, ln, effectLst };
}

export function readDataModel(ctx: DiagramContext, standalone = false): DiagramDataModel {
    let ptLst: readonly DiagramPoint[] | undefined;
    let cxnLst: DiagramDataModel['cxnLst'];
    let bg: DiagramDataModel['bg'];
    let whole: DiagramDataModel['whole'];
    let extLst: DiagramDataModel['extLst'];
    ctx.sequence(['ptLst', 'cxnLst', 'bg', 'whole', 'extLst'], (child) => {
        switch (child.name) {
            case 'ptLst':
                ptLst = readEntries(ctx, 'pt', readPoint);
                break;
            case 'cxnLst':
                cxnLst = readEntries(ctx, 'cxn', readConnection);
                break;
            case 'bg': {
                const { fill, effectLst } = readFormatting(ctx, 'bg');
                bg = { fill, effectLst };
                break;
            }
            case 'whole': {
                const { ln, effectLst } = readFormatting(ctx, 'whole');
                whole = { ln, effectLst };
                break;
            }
            case 'extLst':
                extLst = standalone ? dataExtensions(ctx) : ctx.extensions();
                break;
        }
    });
    return { ptLst: ctx.required(ptLst, '<dgm:ptLst>'), cxnLst, bg, whole, extLst };
}

/** 流式读取图示数据，不求值布局或解引用连接。 @public */
export function parseDiagramDataPart(part: Part): DiagramDataPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const ctx = new DiagramContext(r, part.path, r.readRoot(), 'dataModel');
        const model = readDataModel(ctx, true);
        return { ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()), ...model };
    });
}
