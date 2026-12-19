import { type DrawingColor, readDrawingColor } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from '../../../common/xml-attr.js';
import type { SlideContext } from '../../common-slide/context.js';
import { choice, empty, int, percent } from './values.js';

/** CT_TLAnimVariant 的单个值。fltVal 按 xsd:float 校验并保留数值字面量，避免特殊值和精度丢失。 @public */
export type SlideAnimationValue =
    | { readonly type: 'boolVal'; readonly val: boolean }
    | { readonly type: 'intVal'; readonly val: number }
    | { readonly type: 'fltVal'; readonly val: string }
    | { readonly type: 'strVal'; readonly val: string }
    | { readonly type: 'clrVal'; readonly color: DrawingColor };

/** p:tav 的时间、公式和可选值。时间单位为千分之一百分点。 @public */
export interface SlideAnimationKeyframe {
    readonly tm: number | 'indefinite' | undefined;
    readonly fmla: string | undefined;
    readonly val: SlideAnimationValue | undefined;
}

const floatPattern = /^(?:[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?|-?INF|NaN)$/;

export function readVariant(ctx: SlideContext, tag: XmlStartTag): SlideAnimationValue {
    const result = choice<SlideAnimationValue>(ctx, tag, (child) => {
        const type = child.name;
        if (type === 'clrVal')
            return {
                type,
                color: readDrawingColor(ctx.r, ctx.dmlNs, type, 'INVALID_DRAWING', ctx.path),
            };
        const field = `${type}/@val`;
        let value: SlideAnimationValue;
        switch (type) {
            case 'boolVal':
                value = { type, val: ctx.required(ctx.bool(child, 'val'), field) };
                break;
            case 'intVal':
                value = { type, val: ctx.required(int(ctx, child, 'val'), field) };
                break;
            case 'strVal':
                value = { type, val: ctx.required(child.attr('val'), field) };
                break;
            case 'fltVal': {
                const val = trimXmlWs(ctx.required(child.attr('val'), field));
                if (!floatPattern.test(val)) ctx.fail('Invalid fltVal/@val');
                value = { type, val };
                break;
            }
            default:
                return ctx.fail(`Unexpected <${type}> in <${tag.name}>`);
        }
        empty(ctx, child);
        return value;
    });
    return ctx.required(result, `animation value in <${tag.name}>`);
}

export function readKeyframes(ctx: SlideContext): readonly SlideAnimationKeyframe[] {
    const list: SlideAnimationKeyframe[] = [];
    ctx.r.readChildren((tag) => {
        if (tag.namespace !== ctx.pmlNs) return;
        if (tag.name !== 'tav') ctx.fail(`Unexpected <${tag.name}> in <tavLst>`);
        const raw = tag.attr('tm');
        const tm =
            raw !== undefined && trimXmlWs(raw) === 'indefinite'
                ? 'indefinite'
                : percent(ctx, tag, 'tm');
        const fmla = tag.attr('fmla');
        let val: SlideAnimationValue | undefined;
        ctx.sequence(
            tag,
            ['val'],
            (child) => {
                val = readVariant(ctx, child);
            },
            { pmlOnly: true },
        );
        list.push({ tm, fmla, val });
    });
    return list;
}
