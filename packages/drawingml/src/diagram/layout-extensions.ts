import type { XmlStartTag } from '@ooxml-inspector/xml';
import { type DrawingShapeProperties, readDrawingShapeProperties } from '../main/shape-props.js';
import { type DrawingTextListStyle, readDrawingTextListStyle } from '../main/text-body.js';
import { type DrawingTextBullet, readAutoNumber, readBulletBlip } from '../main/text-bullet.js';
import type { DiagramContext } from './context.js';

const NUMBER_NS = 'http://schemas.microsoft.com/office/drawing/2016/11/diagram';
const STYLE_NS = 'http://schemas.microsoft.com/office/drawing/2016/12/diagram';
const NUMBER_URI = '{4F341089-5ED1-44EC-B178-C955D00A3D55}';
const LIST_URI = '{68A01E43-0DF5-4B5B-8FA6-DAF915123BFB}';
const SHAPE_URI = '{B698B0E9-8C71-41B9-8309-B3DCBF30829C}';

/** 单层过渡节点的编号声明。 @public */
export interface DiagramAutoBulletNode {
    readonly lvl: number;
    readonly ptType: 'sibTrans' | 'parTrans';
    readonly buPr: {
        readonly prefix: string | undefined;
        readonly leadZeros: boolean | undefined;
        readonly bullet: DrawingTextBullet;
    };
}

/** 布局定义根元素已识别的编号和列表样式扩展。 @public */
export type DiagramLayoutExtension =
    | {
          readonly type: 'autoBuNodeInfoLst';
          readonly uri: string;
          readonly autoBuNodeInfo: readonly DiagramAutoBulletNode[];
      }
    | { readonly type: 'lstStyle'; readonly uri: string; readonly lstStyle: DrawingTextListStyle };

/** 布局形状的局部格式扩展。 @public */
export interface DiagramLayoutShapeExtension {
    readonly type: 'spPr';
    readonly uri: string;
    readonly spPr: DrawingShapeProperties;
}

function single<T>(ctx: DiagramContext, name: string, read: (tag: XmlStartTag) => T): T {
    let value: T | undefined;
    ctx.r.readChildren((child) => {
        if (value !== undefined) ctx.fail(`Expected a single ${name}`);
        value = read(child);
    });
    return ctx.required(value, name);
}
function bullet(ctx: DiagramContext, tag: XmlStartTag): DrawingTextBullet {
    if (tag.namespace !== ctx.main) ctx.fail('Expected DrawingML bullet');
    switch (tag.name) {
        case 'buNone':
            ctx.empty();
            return { type: 'buNone' };
        case 'buChar':
            ctx.empty();
            return { type: 'buChar', char: ctx.required(tag.attr('char'), 'buChar/@char') };
        case 'buAutoNum': {
            const value = readAutoNumber(tag, 'INVALID_DRAWING', ctx.path);
            ctx.empty();
            return value;
        }
        case 'buBlip':
            return {
                type: 'buBlip',
                blip: readBulletBlip(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path),
            };
        default:
            return ctx.fail('Expected DrawingML bullet');
    }
}
function nodes(ctx: DiagramContext) {
    const items: DiagramAutoBulletNode[] = [];
    ctx.r.readChildren((child) => {
        if (child.namespace !== NUMBER_NS || child.name !== 'autoBuNodeInfo')
            ctx.fail('Expected <autoBuNodeInfo>');
        const lvl = ctx.uint(child, 'lvl');
        const ptType = ctx.required(
            ctx.token(child, 'ptType', ['sibTrans', 'parTrans'] as const),
            'autoBuNodeInfo/@ptType',
        );
        const buPr = single(ctx, '<buPr>', (tag) => {
            if (tag.namespace !== NUMBER_NS || tag.name !== 'buPr') ctx.fail('Expected <buPr>');
            return {
                prefix: tag.attr('prefix'),
                leadZeros: ctx.bool(tag, 'leadZeros'),
                bullet: single(ctx, 'DrawingML bullet', (b) => bullet(ctx, b)),
            };
        });
        items.push({ lvl, ptType, buPr });
    });
    return items;
}

export function layoutExtensions(ctx: DiagramContext) {
    return ctx.extensions<DiagramLayoutExtension>((uri) => {
        if (ctx.strict) return;
        switch (uri.toUpperCase()) {
            case NUMBER_URI:
                return single<DiagramLayoutExtension>(ctx, '<autoBuNodeInfoLst>', (tag) => {
                    if (tag.namespace !== NUMBER_NS || tag.name !== 'autoBuNodeInfoLst')
                        ctx.fail('Expected <autoBuNodeInfoLst>');
                    return { type: 'autoBuNodeInfoLst', uri, autoBuNodeInfo: nodes(ctx) };
                });
            case LIST_URI:
                return single<DiagramLayoutExtension>(ctx, '<lstStyle>', (tag) => {
                    if (tag.namespace !== STYLE_NS || tag.name !== 'lstStyle')
                        ctx.fail('Expected <lstStyle>');
                    return {
                        type: 'lstStyle',
                        uri,
                        lstStyle: readDrawingTextListStyle(
                            ctx.r,
                            tag,
                            ctx.main,
                            'INVALID_DRAWING',
                            ctx.path,
                        ),
                    };
                });
        }
    });
}
export function shapeExtensions(ctx: DiagramContext) {
    return ctx.extensions<DiagramLayoutShapeExtension>((uri) => {
        if (ctx.strict || uri.toUpperCase() !== SHAPE_URI) return;
        return single<DiagramLayoutShapeExtension>(ctx, '<spPr>', (tag) => {
            if (tag.namespace !== STYLE_NS || tag.name !== 'spPr') ctx.fail('Expected <spPr>');
            return {
                type: 'spPr',
                uri,
                spPr: readDrawingShapeProperties(ctx.r, tag, ctx.main, 'INVALID_DRAWING', ctx),
            };
        });
    });
}
