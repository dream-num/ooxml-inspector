import {
    type DrawingAnimationTarget,
    type DrawingEmbeddedWavAudioFile,
    readDrawingAnimationTarget,
} from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from '../../../common/xml-attr.js';
import type { SlideContext } from '../../common-slide/context.js';
import { choice, empty, uint } from './values.js';

const chartTypes = ['gridLegend', 'series', 'category', 'ptInSeries', 'ptInCategory'] as const;

/** 形状内部的动画目标，文本范围保留声明的起止索引。 @public */
export type SlideShapeTarget =
    | { readonly type: 'bg' }
    | { readonly type: 'subSp'; readonly spid: string }
    | {
          readonly type: 'oleChartEl';
          readonly chartType: (typeof chartTypes)[number];
          readonly lvl: number | undefined;
      }
    | {
          readonly type: 'txEl';
          readonly range:
              | { readonly type: 'charRg' | 'pRg'; readonly st: number; readonly end: number }
              | undefined;
      }
    | { readonly type: 'graphicEl'; readonly value: DrawingAnimationTarget };

/** p:tgtEl 的目标声明，不解引用形状或声音。 @public */
export type SlideTimeTarget =
    | { readonly type: 'sldTgt' }
    | ({ readonly type: 'sndTgt' } & DrawingEmbeddedWavAudioFile)
    | { readonly type: 'inkTgt'; readonly spid: string }
    | {
          readonly type: 'spTgt';
          readonly spid: number;
          readonly target: SlideShapeTarget | undefined;
      };

function shapeId(ctx: SlideContext, tag: XmlStartTag) {
    return trimXmlWs(ctx.required(tag.attr('spid'), `${tag.name}/@spid`)).replace(
        /[ \t\r\n]+/g,
        ' ',
    );
}

function shapeTarget(ctx: SlideContext, tag: XmlStartTag): SlideShapeTarget {
    switch (tag.name) {
        case 'bg':
            empty(ctx, tag);
            return { type: 'bg' };
        case 'subSp': {
            const spid = shapeId(ctx, tag);
            empty(ctx, tag);
            return { type: 'subSp', spid };
        }
        case 'oleChartEl': {
            const chartType = ctx.required(
                ctx.enumAttr(tag, 'type', chartTypes),
                'oleChartEl/@type',
            );
            const lvl = uint(ctx, tag, 'lvl');
            empty(ctx, tag);
            return { type: 'oleChartEl', chartType, lvl };
        }
        case 'txEl':
            return {
                type: 'txEl',
                range: choice(ctx, tag, (item) => {
                    const type = item.name;
                    if (type !== 'pRg' && type !== 'charRg')
                        return ctx.fail(`Unexpected <${type}> in <txEl>`);
                    const st = ctx.required(uint(ctx, item, 'st'), `${type}/@st`);
                    const end = ctx.required(uint(ctx, item, 'end'), `${type}/@end`);
                    empty(ctx, item);
                    return { type, st, end } as const;
                }),
            };
        case 'graphicEl':
            return {
                type: 'graphicEl',
                value: readDrawingAnimationTarget(ctx.r, ctx.dmlNs, 'INVALID_DRAWING', ctx.path),
            };
        default:
            return ctx.fail(`Unexpected <${tag.name}> in <spTgt>`);
    }
}

export function readTarget(ctx: SlideContext, tag: XmlStartTag): SlideTimeTarget {
    return ctx.required(
        choice<SlideTimeTarget>(ctx, tag, (item) => {
            switch (item.name) {
                case 'sldTgt':
                    empty(ctx, item);
                    return { type: 'sldTgt' };
                case 'sndTgt': {
                    const embed = ctx.required(item.attr('embed', ctx.relNs), 'sndTgt/@r:embed');
                    const name = item.attr('name');
                    empty(ctx, item);
                    return { type: 'sndTgt', embed, name };
                }
                case 'inkTgt': {
                    const spid = shapeId(ctx, item);
                    empty(ctx, item);
                    return { type: 'inkTgt', spid };
                }
                case 'spTgt':
                    return {
                        type: 'spTgt',
                        spid: ctx.required(uint(ctx, item, 'spid'), 'spTgt/@spid'),
                        target: choice(ctx, item, (child) => shapeTarget(ctx, child)),
                    };
                default:
                    return ctx.fail(`Unexpected <${item.name}> in <tgtEl>`);
            }
        }),
        'target in <tgtEl>',
    );
}
