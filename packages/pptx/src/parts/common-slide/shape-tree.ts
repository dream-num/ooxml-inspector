import {
    readDrawingBlipFill,
    readDrawingGroupShapeProperties,
    readDrawingNonVisualConnectorProps,
    readDrawingNonVisualGroupShapeProps,
    readDrawingNonVisualPictureProps,
    readDrawingNonVisualShapeProps,
    readDrawingShapeProperties,
    readDrawingShapeStyle,
    readDrawingTextBody,
} from '@ooxml-inspector/drawingml';
import type {
    DrawingBlipFill,
    DrawingGroupShapeProperties,
    DrawingShapeProperties,
    DrawingShapeStyle,
    DrawingTextBody,
} from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { isAlternate, readListAlternate } from '../shared/alternate.js';
import type { SlideContext } from './context.js';
import { readGraphicFrame } from './graphic.js';
import { readNonVisual } from './non-visual.js';
import type { NonVisual } from './non-visual.js';
import type {
    AlternateContentObject,
    ConnectorObject,
    GroupShapeObject,
    PictureObject,
    ShapeObject,
    ShapeTreeObject,
} from './types.js';

const MAX_OBJECT_DEPTH = 32;
const SHAPE_ORDER = {
    sp: ['nvSpPr', 'spPr', 'style', 'txBody', 'extLst'],
    pic: ['nvPicPr', 'blipFill', 'spPr', 'style', 'extLst'],
    cxnSp: ['nvCxnSpPr', 'spPr', 'style', 'extLst'],
} as const;

function readShape(
    ctx: SlideContext,
    tag: XmlStartTag,
    type: keyof typeof SHAPE_ORDER,
): ShapeObject | PictureObject | ConnectorObject {
    const { r, dmlNs, path } = ctx;
    const useBgFill = type === 'sp' ? ctx.bool(tag, 'useBgFill') : undefined;
    const order = SHAPE_ORDER[type];
    let nvSpPr: NonVisual<ShapeObject['cNvSpPr']> | undefined;
    let nvPicPr: NonVisual<PictureObject['cNvPicPr']> | undefined;
    let nvCxnSpPr: NonVisual<ConnectorObject['cNvCxnSpPr']> | undefined;
    let style: DrawingShapeStyle | undefined;
    let blipFill: DrawingBlipFill | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txBody: DrawingTextBody | undefined;
    let extensions = ctx.modifiedExtensions();
    ctx.sequence(
        tag,
        order,
        (child, key) => {
            switch (key) {
                case 'nvSpPr':
                    nvSpPr = readNonVisual(ctx, child, 'cNvSpPr', readDrawingNonVisualShapeProps);
                    break;
                case 'nvPicPr':
                    nvPicPr = readNonVisual(
                        ctx,
                        child,
                        'cNvPicPr',
                        readDrawingNonVisualPictureProps,
                    );
                    break;
                case 'nvCxnSpPr':
                    nvCxnSpPr = readNonVisual(
                        ctx,
                        child,
                        'cNvCxnSpPr',
                        readDrawingNonVisualConnectorProps,
                    );
                    break;
                case 'blipFill':
                    blipFill = readDrawingBlipFill(r, child, dmlNs, 'INVALID_DRAWING', path);
                    break;
                case 'spPr':
                    spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_DRAWING', ctx);
                    break;
                case 'txBody':
                    txBody = readDrawingTextBody(r, dmlNs, 'INVALID_DRAWING', path);
                    break;
                case 'style':
                    style = readDrawingShapeStyle(r, dmlNs, 'INVALID_DRAWING', path);
                    break;
                case 'extLst':
                    extensions = ctx.modifiedExtensions(child);
                    break;
            }
        },
        { required: type === 'pic' ? ['nvPicPr', 'blipFill', 'spPr'] : [order[0], 'spPr'] },
    );
    const base = { spPr: ctx.required(spPr, '<spPr>'), style, ...extensions };
    switch (type) {
        case 'sp': {
            const { cNvPr, props: cNvSpPr, nvPr } = ctx.required(nvSpPr, '<nvSpPr>');
            return { type, ...base, cNvPr, cNvSpPr, nvPr, useBgFill, txBody };
        }
        case 'pic': {
            const { cNvPr, props: cNvPicPr, nvPr } = ctx.required(nvPicPr, '<nvPicPr>');
            return {
                type,
                ...base,
                cNvPr,
                cNvPicPr,
                nvPr,
                blipFill: ctx.required(blipFill, '<blipFill>'),
            };
        }
        case 'cxnSp': {
            const { cNvPr, props: cNvCxnSpPr, nvPr } = ctx.required(nvCxnSpPr, '<nvCxnSpPr>');
            return { type, ...base, cNvPr, cNvCxnSpPr, nvPr };
        }
    }
}

function readAlternate(
    ctx: SlideContext,
    tag: XmlStartTag,
    depth: number,
    inChoice: boolean,
): AlternateContentObject {
    return readListAlternate(ctx, tag, (branch) => {
        const objects: ShapeTreeObject[] = [];
        ctx.r.readChildren((child) => {
            if (child.namespace === ctx.pmlNs || isAlternate(child))
                objects.push(readObject(ctx, child, depth, inChoice || branch.name === 'Choice'));
        });
        return { objects };
    });
}

function readObject(
    ctx: SlideContext,
    tag: XmlStartTag,
    depth: number,
    inChoice: boolean,
): ShapeTreeObject {
    if (depth > MAX_OBJECT_DEPTH) ctx.fail(`Shape nesting exceeds ${MAX_OBJECT_DEPTH}`);
    if (isAlternate(tag)) return readAlternate(ctx, tag, depth + 1, inChoice);
    switch (tag.name) {
        case 'sp':
        case 'pic':
        case 'cxnSp':
            return readShape(ctx, tag, tag.name);
        case 'graphicFrame':
            return readGraphicFrame(
                ctx,
                tag,
                (child) => {
                    const preview = readShape(ctx, child, 'pic');
                    if (preview.type !== 'pic') ctx.fail('Expected OLE preview picture');
                    return preview;
                },
                inChoice,
            );
        case 'grpSp':
            return readGroup(ctx, tag, depth + 1, inChoice);
        case 'contentPart': {
            const rId = ctx.relId(tag);
            ctx.sequence(tag, [], () => {});
            return { type: 'contentPart', rId };
        }
        default:
            return ctx.fail(`Unexpected shape tree object <${tag.name}>`);
    }
}

/** 根形状树和嵌套组合共用 CT_GroupShape。 */
export function readGroup(
    ctx: SlideContext,
    tag: XmlStartTag,
    depth = 0,
    inChoice = false,
): GroupShapeObject {
    let nv: NonVisual<GroupShapeObject['cNvGrpSpPr']> | undefined;
    let grpSpPr: DrawingGroupShapeProperties | undefined;
    const children: ShapeTreeObject[] = [];
    let extensions: GroupShapeObject['extLst'] | undefined;
    let extLstMod: boolean | undefined;
    ctx.r.readChildren((child) => {
        if (child.namespace !== ctx.pmlNs && !isAlternate(child)) return;
        if (!nv && child.name === 'nvGrpSpPr') {
            nv = readNonVisual(ctx, child, 'cNvGrpSpPr', readDrawingNonVisualGroupShapeProps);
        } else if (nv && !grpSpPr && child.name === 'grpSpPr') {
            grpSpPr = readDrawingGroupShapeProperties(
                ctx.r,
                child,
                ctx.dmlNs,
                'INVALID_DRAWING',
                ctx.path,
            );
        } else if (!grpSpPr || extensions) {
            ctx.fail(`Unexpected <${child.name}> in <${tag.name}>`);
        } else if (child.name === 'extLst') {
            ({ extLst: extensions, extLstMod } = ctx.modifiedExtensions(child));
        } else children.push(readObject(ctx, child, depth, inChoice));
    });
    const { cNvPr, props: cNvGrpSpPr, nvPr } = ctx.required(nv, '<nvGrpSpPr>');
    return {
        type: 'grpSp',
        cNvPr,
        cNvGrpSpPr,
        nvPr,
        grpSpPr: ctx.required(grpSpPr, '<grpSpPr>'),
        children,
        extLst: extensions ?? [],
        extLstMod,
    };
}
