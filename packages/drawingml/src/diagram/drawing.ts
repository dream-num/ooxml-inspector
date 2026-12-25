import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { MC_NS, readDrawingAlternatives } from '../common/drawing-alternatives.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { type DrawingMlPartModel, createDrawingMlPartBase } from '../common/namespace.js';
import { type DrawingTransform2D, readDrawingTransform2D } from '../main/geometry.js';
import {
    type DrawingNonVisualGroupShapeProps,
    type DrawingNonVisualShapeProps,
    readDrawingNonVisualGroupShapeProps,
    readDrawingNonVisualShapeProps,
} from '../main/non-visual-locks.js';
import { type DrawingNonVisualProps, readNonVisualDrawingProps } from '../main/non-visual.js';
import {
    type DrawingGroupShapeProperties,
    type DrawingShapeProperties,
    readDrawingGroupShapeProperties,
    readDrawingShapeProperties,
} from '../main/shape-props.js';
import { type DrawingShapeStyle, readDrawingShapeStyle } from '../main/shape-style.js';
import { type DrawingTextBody, readDrawingTextBody } from '../main/text-body.js';
import { DiagramContext } from './context.js';
import { type DiagramModelId, modelId } from './properties.js';

/** SmartArt 缓存绘图中的形状，文字变换与形状变换独立。 @public */
export interface DiagramDrawingShape {
    readonly type: 'sp';
    readonly modelId: DiagramModelId;
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvSpPr: DrawingNonVisualShapeProps;
    readonly spPr: DrawingShapeProperties;
    readonly style: DrawingShapeStyle | undefined;
    readonly txBody: DrawingTextBody | undefined;
    readonly txXfrm: DrawingTransform2D | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 形状树和组合保留全部兼容分支，不选择生效内容。 @public */
export interface DiagramDrawingAlternateContent {
    readonly type: 'alternateContent';
    readonly choices: readonly {
        readonly requires: string;
        readonly requiresNamespaces: readonly string[];
        readonly objects: readonly DiagramDrawingObject[];
    }[];
    readonly fallback: { readonly objects: readonly DiagramDrawingObject[] } | undefined;
}

/** @public */
export type DiagramDrawingObject =
    | DiagramDrawingShape
    | DiagramDrawingGroup
    | DiagramDrawingAlternateContent;

/** 缓存绘图的根形状树或嵌套组合。 @public */
export interface DiagramDrawingGroup {
    readonly type: 'spTree' | 'grpSp';
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvGrpSpPr: DrawingNonVisualGroupShapeProps;
    readonly grpSpPr: DrawingGroupShapeProperties;
    readonly children: readonly DiagramDrawingObject[];
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** SmartArt 上一次布局的绘图缓存（MS-ODRAWXML §2.1.3）。 @public */
export interface DiagramDrawingPart extends DrawingMlPartModel {
    readonly spTree: DiagramDrawingGroup;
}

function nonVisual<T>(ctx: DiagramContext, key: string, read: (tag: XmlStartTag) => T) {
    let cNvPr: DrawingNonVisualProps | undefined;
    let props: T | undefined;
    ctx.sequence(['cNvPr', key], (child) => {
        if (child.name === 'cNvPr')
            cNvPr = readNonVisualDrawingProps(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx.path);
        else props = read(child);
    });
    return {
        cNvPr: ctx.required(cNvPr, '<dsp:cNvPr>'),
        props: ctx.required(props, `<dsp:${key}>`),
    };
}

function readShape(ctx: DiagramContext, tag: XmlStartTag): DiagramDrawingShape {
    const id = ctx.required(modelId(ctx, tag, 'modelId'), 'dsp:sp/@modelId');
    let cNvPr: DrawingNonVisualProps | undefined;
    let cNvSpPr: DrawingNonVisualShapeProps | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let style: DrawingShapeStyle | undefined;
    let txBody: DrawingTextBody | undefined;
    let txXfrm: DrawingTransform2D | undefined;
    let extLst: DiagramDrawingShape['extLst'];
    ctx.sequence(['nvSpPr', 'spPr', 'style', 'txBody', 'txXfrm', 'extLst'], (child) => {
        switch (child.name) {
            case 'nvSpPr':
                ({ cNvPr, props: cNvSpPr } = nonVisual(ctx, 'cNvSpPr', (item) =>
                    readDrawingNonVisualShapeProps(
                        ctx.r,
                        item,
                        ctx.main,
                        'INVALID_DRAWING',
                        ctx.path,
                    ),
                ));
                break;
            case 'spPr':
                spPr = readDrawingShapeProperties(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx);
                break;
            case 'style':
                style = readDrawingShapeStyle(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path);
                break;
            case 'txBody':
                txBody = readDrawingTextBody(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path);
                break;
            case 'txXfrm':
                txXfrm = readDrawingTransform2D(
                    ctx.r,
                    child,
                    ctx.main,
                    'INVALID_DRAWING',
                    ctx.path,
                );
                break;
            case 'extLst':
                extLst = ctx.extensions();
                break;
        }
    });
    return {
        type: 'sp',
        modelId: id,
        cNvPr: ctx.required(cNvPr, '<dsp:nvSpPr>'),
        cNvSpPr: ctx.required(cNvSpPr, '<dsp:nvSpPr>'),
        spPr: ctx.required(spPr, '<dsp:spPr>'),
        style,
        txBody,
        txXfrm,
        extLst,
    };
}

const MAX_DEPTH = 32;
function readAlternate(
    ctx: DiagramContext,
    tag: XmlStartTag,
    depth: number,
): DiagramDrawingAlternateContent {
    return readDrawingAlternatives(ctx, tag, () => {
        const objects: DiagramDrawingObject[] = [];
        ctx.r.readChildren((child) => {
            const object = readObject(ctx, child, depth);
            if (object) objects.push(object);
        });
        return { objects };
    });
}

function readObject(
    ctx: DiagramContext,
    tag: XmlStartTag,
    depth: number,
): DiagramDrawingObject | undefined {
    const alternate = tag.namespace === MC_NS && tag.name === 'AlternateContent';
    if (!alternate && tag.namespace !== ctx.ns) {
        if (tag.namespace === ctx.main || tag.namespace === MC_NS)
            ctx.fail(`Unexpected <${tag.name}> in diagram drawing`);
        return undefined;
    }
    if (!alternate && tag.name === 'sp') return readShape(ctx, tag);
    if (depth >= MAX_DEPTH) ctx.fail(`Diagram drawing nesting exceeds ${MAX_DEPTH}`);
    if (alternate) return readAlternate(ctx, tag, depth + 1);
    if (tag.name === 'grpSp') return readGroup(ctx, depth + 1);
    return ctx.fail(`Unexpected <dsp:${tag.name}> in diagram drawing`);
}

function readGroup(ctx: DiagramContext, depth: number): DiagramDrawingGroup {
    let cNvPr: DrawingNonVisualProps | undefined;
    let cNvGrpSpPr: DrawingNonVisualGroupShapeProps | undefined;
    let grpSpPr: DrawingGroupShapeProperties | undefined;
    const children: DiagramDrawingObject[] = [];
    let extLst: DiagramDrawingGroup['extLst'];
    ctx.r.readChildren((child) => {
        if (child.namespace === ctx.ns && child.name === 'nvGrpSpPr' && !cNvPr) {
            ({ cNvPr, props: cNvGrpSpPr } = nonVisual(ctx, 'cNvGrpSpPr', (item) =>
                readDrawingNonVisualGroupShapeProps(
                    ctx.r,
                    item,
                    ctx.main,
                    'INVALID_DRAWING',
                    ctx.path,
                ),
            ));
            return;
        }
        if (child.namespace === ctx.ns && child.name === 'grpSpPr' && cNvPr && !grpSpPr) {
            grpSpPr = readDrawingGroupShapeProperties(
                ctx.r,
                child,
                ctx.main,
                'INVALID_DRAWING',
                ctx.path,
            );
            return;
        }
        if (child.namespace === ctx.ns && child.name === 'extLst' && grpSpPr && !extLst) {
            extLst = ctx.extensions();
            return;
        }
        const object = readObject(ctx, child, depth);
        if (!object) return;
        if (!grpSpPr || extLst) ctx.fail('Misplaced object in diagram drawing group');
        children.push(object);
    });
    return {
        type: depth === 0 ? 'spTree' : 'grpSp',
        cNvPr: ctx.required(cNvPr, '<dsp:nvGrpSpPr>'),
        cNvGrpSpPr: ctx.required(cNvGrpSpPr, '<dsp:nvGrpSpPr>'),
        grpSpPr: ctx.required(grpSpPr, '<dsp:grpSpPr>'),
        children,
        extLst,
    };
}

/** 读取图示绘图缓存，不根据数据模型重新生成布局。 @public */
export function parseDiagramDrawingPart(part: Part): DiagramDrawingPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const ctx = new DiagramContext(r, part.path, r.readRoot(), 'drawing');
        let spTree: DiagramDrawingGroup | undefined;
        ctx.sequence(['spTree'], () => {
            spTree = readGroup(ctx, 0);
        });
        return {
            ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()),
            spTree: ctx.required(spTree, '<dsp:spTree>'),
        };
    });
}
