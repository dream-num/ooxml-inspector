import { parsePositivePercentage } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { SlideContext } from '../../common-slide/context.js';
import { type SlideTimeTarget, readTarget } from './target.js';
import { choice, empty, percent, time, uint } from './values.js';

const events = [
    'onBegin',
    'onEnd',
    'begin',
    'end',
    'onClick',
    'onDblClick',
    'onMouseOver',
    'onMouseOut',
    'onNext',
    'onPrev',
    'onStopAudio',
] as const;

/** 触发条件，delay 为毫秒或 indefinite。 @public */
export interface SlideTimeCondition {
    readonly evt: (typeof events)[number] | undefined;
    readonly delay: number | 'indefinite' | undefined;
    readonly trigger:
        | { readonly type: 'tgtEl'; readonly target: SlideTimeTarget }
        | { readonly type: 'tn'; readonly val: number }
        | { readonly type: 'rtn'; readonly val: 'first' | 'last' | 'all' }
        | undefined;
}

/** 迭代间隔按绝对毫秒或千分之一百分点区分。 @public */
export interface SlideTimeIteration {
    readonly type: 'el' | 'wd' | 'lt' | undefined;
    readonly backwards: boolean | undefined;
    readonly interval:
        | { readonly type: 'tmAbs'; readonly val: number | 'indefinite' }
        | { readonly type: 'tmPct'; readonly val: number };
}

export function condition(ctx: SlideContext, tag: XmlStartTag): SlideTimeCondition {
    const evt = ctx.enumAttr(tag, 'evt', events);
    const delay = time(ctx, tag, 'delay');
    const trigger = choice<NonNullable<SlideTimeCondition['trigger']>>(ctx, tag, (child) => {
        switch (child.name) {
            case 'tgtEl':
                return { type: 'tgtEl', target: readTarget(ctx, child) };
            case 'tn': {
                const val = ctx.required(uint(ctx, child, 'val'), 'tn/@val');
                empty(ctx, child);
                return { type: 'tn', val };
            }
            case 'rtn': {
                const val = ctx.required(
                    ctx.enumAttr(child, 'val', ['first', 'last', 'all']),
                    'rtn/@val',
                );
                empty(ctx, child);
                return { type: 'rtn', val };
            }
            default:
                return ctx.fail(`Unexpected <${child.name}> in <${tag.name}>`);
        }
    });
    return { evt, delay, trigger };
}

export function conditions(ctx: SlideContext, tag: XmlStartTag): readonly SlideTimeCondition[] {
    const result: SlideTimeCondition[] = [];
    ctx.r.readChildren((child) => {
        if (child.namespace !== ctx.pmlNs) return;
        if (child.name !== 'cond') ctx.fail(`Unexpected <${child.name}> in <${tag.name}>`);
        result.push(condition(ctx, child));
    });
    if (!result.length) ctx.fail(`Missing <cond> in <${tag.name}>`);
    return result;
}

export function iteration(ctx: SlideContext, tag: XmlStartTag): SlideTimeIteration {
    const type = ctx.enumAttr(tag, 'type', ['el', 'wd', 'lt']);
    const backwards = ctx.bool(tag, 'backwards');
    const interval = choice<SlideTimeIteration['interval']>(ctx, tag, (child) => {
        if (child.name === 'tmAbs') {
            const val = ctx.required(time(ctx, child, 'val'), 'tmAbs/@val');
            empty(ctx, child);
            return { type: 'tmAbs', val };
        }
        if (child.name !== 'tmPct') ctx.fail(`Unexpected <${child.name}> in <iterate>`);
        const val = ctx.required(percent(ctx, child, 'val', parsePositivePercentage), 'tmPct/@val');
        empty(ctx, child);
        return { type: 'tmPct', val };
    });
    return { type, backwards, interval: ctx.required(interval, '<tmAbs> or <tmPct>') };
}
