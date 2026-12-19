import {
    type DrawingColor,
    parseDrawingPercentage,
    parseFixedPercentage,
    readDrawingColor,
} from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { SlideContext } from '../../common-slide/context.js';
import type { SlideCommonBehavior } from './types.js';
import { choice, empty, int, percent } from './values.js';

/** 运动或缩放坐标，单位为千分之一百分点。 @public */
export interface SlideAnimationPoint {
    readonly x: number;
    readonly y: number;
}

/** 颜色动画的相对变化，h 为六万分之一度，其余分量为千分之一百分点。 @public */
export type SlideAnimationColorBy =
    | { readonly type: 'rgb'; readonly r: number; readonly g: number; readonly b: number }
    | { readonly type: 'hsl'; readonly h: number; readonly s: number; readonly l: number };

interface Points {
    readonly by: SlideAnimationPoint | undefined;
    readonly from: SlideAnimationPoint | undefined;
    readonly to: SlideAnimationPoint | undefined;
}

/** 旋转角和运动路径的 rAng 均以六万分之一度计。 */
export type TransformNode = { readonly cBhvr: SlideCommonBehavior } & (
    | {
          readonly type: 'animClr';
          readonly clrSpc: 'rgb' | 'hsl' | undefined;
          readonly dir: 'cw' | 'ccw' | undefined;
          readonly by: SlideAnimationColorBy | undefined;
          readonly from: DrawingColor | undefined;
          readonly to: DrawingColor | undefined;
      }
    | (Points & {
          readonly type: 'animMotion';
          readonly origin: 'parent' | 'layout' | undefined;
          readonly path: string | undefined;
          readonly pathEditMode: 'relative' | 'fixed' | undefined;
          readonly rAng: number | undefined;
          readonly ptsTypes: string | undefined;
          readonly rCtr: SlideAnimationPoint | undefined;
      })
    | (Points & { readonly type: 'animScale'; readonly zoomContents: boolean | undefined })
    | {
          readonly type: 'animRot';
          readonly by: number | undefined;
          readonly from: number | undefined;
          readonly to: number | undefined;
      }
    | {
          readonly type: 'cmd';
          /** p:cmd/@type。只保留命令声明，不执行。 */
          readonly commandType: 'evt' | 'call' | 'verb' | undefined;
          readonly cmd: string | undefined;
      }
);

function point(ctx: SlideContext, tag: XmlStartTag): SlideAnimationPoint {
    const x = ctx.required(percent(ctx, tag, 'x', parseDrawingPercentage), `${tag.name}/@x`);
    const y = ctx.required(percent(ctx, tag, 'y', parseDrawingPercentage), `${tag.name}/@y`);
    empty(ctx, tag);
    return { x, y };
}

function colorBy(ctx: SlideContext, tag: XmlStartTag): SlideAnimationColorBy {
    const by = choice<SlideAnimationColorBy>(ctx, tag, (child) => {
        const component = (name: string) =>
            ctx.required(percent(ctx, child, name, parseFixedPercentage), `${child.name}/@${name}`);
        const type = child.name;
        if (type === 'rgb') {
            const r = component('r');
            const g = component('g');
            const b = component('b');
            empty(ctx, child);
            return { type, r, g, b };
        }
        if (type !== 'hsl') return ctx.fail(`Unexpected <${type}> in <by>`);
        const h = ctx.required(int(ctx, child, 'h'), 'hsl/@h');
        const s = component('s');
        const l = component('l');
        empty(ctx, child);
        return { type, h, s, l };
    });
    return ctx.required(by, '<rgb> or <hsl>');
}

export function readTransform(
    ctx: SlideContext,
    tag: XmlStartTag,
    type: TransformNode['type'],
    readCommon: (tag: XmlStartTag) => SlideCommonBehavior,
): TransformNode {
    function children(order: readonly string[] = [], read?: (child: XmlStartTag) => void) {
        let common: SlideCommonBehavior | undefined;
        ctx.sequence(
            tag,
            ['cBhvr', ...order],
            (child) => {
                if (child.name === 'cBhvr') common = readCommon(child);
                else read?.(child);
            },
            { pmlOnly: true, required: ['cBhvr'] },
        );
        return ctx.required(common, '<cBhvr>');
    }
    if (type === 'cmd') {
        const commandType = ctx.enumAttr(tag, 'type', ['evt', 'call', 'verb']);
        return { type, commandType, cmd: tag.attr('cmd'), cBhvr: children() };
    }
    if (type === 'animRot') {
        return {
            type,
            by: int(ctx, tag, 'by'),
            from: int(ctx, tag, 'from'),
            to: int(ctx, tag, 'to'),
            cBhvr: children(),
        };
    }
    if (type === 'animClr') {
        const clrSpc = ctx.enumAttr(tag, 'clrSpc', ['rgb', 'hsl']);
        const dir = ctx.enumAttr(tag, 'dir', ['cw', 'ccw']);
        let by: SlideAnimationColorBy | undefined;
        let from: DrawingColor | undefined;
        let to: DrawingColor | undefined;
        const cBhvr = children(['by', 'from', 'to'], (child) => {
            if (child.name === 'by') by = colorBy(ctx, child);
            else {
                const color = readDrawingColor(
                    ctx.r,
                    ctx.dmlNs,
                    child.name,
                    'INVALID_DRAWING',
                    ctx.path,
                );
                if (child.name === 'from') from = color;
                else to = color;
            }
        });
        return { type, clrSpc, dir, by, from, to, cBhvr };
    }
    const attrs =
        type === 'animScale'
            ? ({ type, zoomContents: ctx.bool(tag, 'zoomContents') } as const)
            : ({
                  type,
                  origin: ctx.enumAttr(tag, 'origin', ['parent', 'layout']),
                  path: tag.attr('path'),
                  pathEditMode: ctx.enumAttr(tag, 'pathEditMode', ['relative', 'fixed']),
                  rAng: int(ctx, tag, 'rAng'),
                  ptsTypes: tag.attr('ptsTypes'),
              } as const);
    let by: SlideAnimationPoint | undefined;
    let from: SlideAnimationPoint | undefined;
    let to: SlideAnimationPoint | undefined;
    let rCtr: SlideAnimationPoint | undefined;
    const cBhvr = children(
        type === 'animScale' ? ['by', 'from', 'to'] : ['by', 'from', 'to', 'rCtr'],
        (child) => {
            const value = point(ctx, child);
            switch (child.name) {
                case 'by':
                    by = value;
                    break;
                case 'from':
                    from = value;
                    break;
                case 'to':
                    to = value;
                    break;
                case 'rCtr':
                    rCtr = value;
                    break;
            }
        },
    );
    const common = { by, from, to, cBhvr };
    return attrs.type === 'animScale' ? { ...attrs, ...common } : { ...attrs, ...common, rCtr };
}
