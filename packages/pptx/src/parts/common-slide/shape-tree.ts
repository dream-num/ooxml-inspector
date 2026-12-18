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
import { trimXmlWs } from '../../common/xml-attr.js';
import type { SlideContext } from './context.js';
import { readGraphicFrame } from './graphic.js';
import { readNonVisual } from './non-visual.js';
import type { NonVisual } from './non-visual.js';
import type {
    AlternateContentChoice,
    AlternateContentFallback,
    AlternateContentObject,
    ConnectorObject,
    GroupShapeObject,
    PictureObject,
    ShapeObject,
    ShapeTreeObject,
} from './types.js';

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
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
                    spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_DRAWING', path);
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

function isAlternate(tag: XmlStartTag) {
    return tag.namespace === MC_NS && tag.name === 'AlternateContent';
}

function checkBranchAttributes(ctx: SlideContext, tag: XmlStartTag) {
    for (const attr of tag.attrs()) {
        if (
            (!attr.namespace && !(tag.name === 'Choice' && attr.name === 'Requires')) ||
            (attr.namespace === MC_NS && attr.name === 'Requires') ||
            (attr.namespace === 'http://www.w3.org/XML/1998/namespace' &&
                (attr.name === 'lang' || attr.name === 'space'))
        ) {
            ctx.fail(`Invalid attribute ${attr.name} on <mc:${tag.name}>`);
        }
    }
}

function readAlternate(ctx: SlideContext, tag: XmlStartTag, depth: number): AlternateContentObject {
    checkBranchAttributes(ctx, tag);
    const choices: AlternateContentChoice[] = [];
    let fallback: AlternateContentFallback | undefined;
    function readObjects() {
        const objects: ShapeTreeObject[] = [];
        ctx.r.readChildren((child) => {
            if (child.namespace === ctx.pmlNs || isAlternate(child))
                objects.push(readObject(ctx, child, depth));
        });
        return objects;
    }
    ctx.r.readChildren((branch) => {
        if (branch.namespace === ctx.pmlNs)
            ctx.fail(`Unexpected <${branch.name}> in <mc:AlternateContent>`);
        if (branch.namespace !== MC_NS) return;
        checkBranchAttributes(ctx, branch);
        if (branch.name === 'Choice' && !fallback) {
            const requires = branch.attr('Requires') ?? '';
            const trimmed = trimXmlWs(requires);
            if (!trimmed) ctx.fail('Missing Requires on <mc:Choice>');
            const requiresNamespaces = trimmed.split(/[ \t\r\n]+/).map((prefix) => {
                if (prefix === 'xmlns' || prefix.includes(':'))
                    ctx.fail(`Invalid prefix ${prefix} in Requires`);
                return (
                    branch.resolveNamespace(prefix) ??
                    ctx.fail(`Unbound prefix ${prefix} in Requires`)
                );
            });
            choices.push({ requires, requiresNamespaces, objects: readObjects() });
        } else if (branch.name === 'Fallback' && choices.length && !fallback) {
            fallback = { objects: readObjects() };
        } else ctx.fail(`Unexpected <mc:${branch.name}> in <mc:AlternateContent>`);
    });
    if (!choices.length) ctx.fail('Missing <mc:Choice> in <mc:AlternateContent>');
    return { type: 'alternateContent', choices, fallback };
}

function readObject(ctx: SlideContext, tag: XmlStartTag, depth: number): ShapeTreeObject {
    if (depth > MAX_OBJECT_DEPTH) ctx.fail(`Shape nesting exceeds ${MAX_OBJECT_DEPTH}`);
    if (isAlternate(tag)) return readAlternate(ctx, tag, depth + 1);
    switch (tag.name) {
        case 'sp':
        case 'pic':
        case 'cxnSp':
            return readShape(ctx, tag, tag.name);
        case 'graphicFrame':
            return readGraphicFrame(ctx, tag);
        case 'grpSp':
            return readGroup(ctx, tag, depth + 1);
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
export function readGroup(ctx: SlideContext, tag: XmlStartTag, depth = 0): GroupShapeObject {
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
        } else children.push(readObject(ctx, child, depth));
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
