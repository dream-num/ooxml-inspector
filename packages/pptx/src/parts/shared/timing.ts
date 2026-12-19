import {
    type DrawingAnimationBuild,
    DrawingMlError,
    readDrawingAnimationBuild,
} from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { PptxError } from '../../errors.js';
import type { SlideContext } from '../common-slide/context.js';
import type { ModifiedExtensions } from '../common-slide/types.js';
import { readTimeNodes } from './time-nodes/index.js';
import type { SlideTimeNode } from './time-nodes/types.js';
import { time, uint } from './time-nodes/values.js';

import { isAlternate, readListAlternate } from './alternate.js';
const paragraphs = ['allAtOnce', 'p', 'cust', 'whole'] as const;
const diagrams = [
    'whole',
    'depthByNode',
    'depthByBranch',
    'breadthByNode',
    'breadthByLvl',
    'cw',
    'cwIn',
    'cwOut',
    'ccw',
    'ccwIn',
    'ccwOut',
    'inByRing',
    'outByRing',
    'up',
    'down',
    'allAtOnce',
    'cust',
] as const;
const charts = ['allAtOnce', 'series', 'category', 'seriesEl', 'categoryEl'] as const;

/** 构建模板的层级与时间节点。 @public */
export interface SlideBuildTemplate {
    readonly tnLst: readonly SlideTimeNode[];
    readonly lvl: number | undefined;
}

interface BuildBase {
    readonly spid: number;
    readonly grpId: number;
    readonly uiExpand: boolean | undefined;
}

/** 时间线中的一条构建声明，不解引用形状与组。 @public */
export type SlideBuild = BuildBase &
    (
        | {
              readonly type: 'bldP';
              readonly build: (typeof paragraphs)[number] | undefined;
              readonly bldLvl: number | undefined;
              readonly animBg: boolean | undefined;
              readonly autoUpdateAnimBg: boolean | undefined;
              readonly rev: boolean | undefined;
              /** 毫秒或 indefinite。 */
              readonly advAuto: number | 'indefinite' | undefined;
              readonly tmplLst: readonly SlideBuildTemplate[] | undefined;
          }
        | { readonly type: 'bldDgm'; readonly bld: (typeof diagrams)[number] | undefined }
        | {
              readonly type: 'bldOleChart';
              readonly bld: (typeof charts)[number] | undefined;
              readonly animBg: boolean | undefined;
          }
        | {
              readonly type: 'bldGraphic';
              readonly build:
                  | { readonly type: 'bldAsOne' }
                  | { readonly type: 'bldSub'; readonly value: DrawingAnimationBuild };
          }
    );

/** 构建列表的兼容分支，保留所有分支内的声明顺序。 @public */
export interface SlideBuildAlternateContent {
    readonly type: 'alternateContent';
    readonly choices: readonly {
        readonly requires: string;
        readonly requiresNamespaces: readonly string[];
        readonly builds: readonly (SlideBuild | SlideBuildAlternateContent)[];
    }[];
    readonly fallback:
        | { readonly builds: readonly (SlideBuild | SlideBuildAlternateContent)[] }
        | undefined;
}

/** p:timing 的时间节点、构建列表与扩展。 @public */
export interface SlideTiming extends ModifiedExtensions {
    readonly tnLst: readonly SlideTimeNode[] | undefined;
    readonly bldLst: readonly (SlideBuild | SlideBuildAlternateContent)[] | undefined;
}

function templates(ctx: SlideContext) {
    const list: SlideBuildTemplate[] = [];
    ctx.r.readChildren((tag) => {
        if (tag.namespace !== ctx.pmlNs) return;
        if (tag.name !== 'tmpl' || list.length === 9)
            ctx.fail('Expected at most nine <tmpl> in <tmplLst>');
        const lvl = uint(ctx, tag, 'lvl');
        ctx.sequence(
            tag,
            ['tnLst'],
            () => {
                list.push({ lvl, tnLst: readTimeNodes(ctx) });
            },
            {
                required: ['tnLst'],
                pmlOnly: true,
            },
        );
    });
    return list;
}

function graphic(ctx: SlideContext, tag: XmlStartTag) {
    let build: Extract<SlideBuild, { type: 'bldGraphic' }>['build'] | undefined;
    ctx.sequence(
        tag,
        ['#build'],
        (child) => {
            if (child.name === 'bldAsOne') {
                ctx.sequence(child, [], () => {});
                build = { type: 'bldAsOne' };
            } else {
                try {
                    build = {
                        type: 'bldSub',
                        value: readDrawingAnimationBuild(
                            ctx.r,
                            ctx.dmlNs,
                            'INVALID_DRAWING',
                            ctx.path,
                        ),
                    };
                } catch (cause) {
                    if (!(cause instanceof DrawingMlError)) throw cause;
                    throw new PptxError(ctx.code, cause.message, { path: ctx.path, cause });
                }
            }
        },
        {
            classify: (child) =>
                child.name === 'bldAsOne' || child.name === 'bldSub' ? '#build' : undefined,
            pmlOnly: true,
        },
    );
    return ctx.required(build, '<bldAsOne> or <bldSub>');
}

function readBuild(ctx: SlideContext, tag: XmlStartTag): SlideBuild {
    const base = {
        spid: ctx.required(uint(ctx, tag, 'spid'), `${tag.name}/@spid`),
        grpId: ctx.required(uint(ctx, tag, 'grpId'), `${tag.name}/@grpId`),
        uiExpand: ctx.bool(tag, 'uiExpand'),
    };
    switch (tag.name) {
        case 'bldP': {
            const build = ctx.enumAttr(tag, 'build', paragraphs);
            const bldLvl = uint(ctx, tag, 'bldLvl');
            const animBg = ctx.bool(tag, 'animBg');
            const autoUpdateAnimBg = ctx.bool(tag, 'autoUpdateAnimBg');
            const rev = ctx.bool(tag, 'rev');
            const advAuto = time(ctx, tag, 'advAuto');
            let tmplLst: readonly SlideBuildTemplate[] | undefined;
            ctx.sequence(
                tag,
                ['tmplLst'],
                () => {
                    tmplLst = templates(ctx);
                },
                { pmlOnly: true },
            );
            return {
                ...base,
                type: 'bldP',
                build,
                bldLvl,
                animBg,
                autoUpdateAnimBg,
                rev,
                advAuto,
                tmplLst,
            };
        }
        case 'bldGraphic':
            return { ...base, type: 'bldGraphic', build: graphic(ctx, tag) };
        case 'bldDgm': {
            const bld = ctx.enumAttr(tag, 'bld', diagrams);
            ctx.sequence(tag, [], () => {});
            return { ...base, type: 'bldDgm', bld };
        }
        case 'bldOleChart': {
            const bld = ctx.enumAttr(tag, 'bld', charts);
            const animBg = ctx.bool(tag, 'animBg');
            ctx.sequence(tag, [], () => {});
            return { ...base, type: 'bldOleChart', bld, animBg };
        }
        default:
            return ctx.fail(`Unexpected <${tag.name}> in <bldLst>`);
    }
}

const MAX_BUILD_DEPTH = 32;

function readBuilds(ctx: SlideContext, depth: number): (SlideBuild | SlideBuildAlternateContent)[] {
    const builds: (SlideBuild | SlideBuildAlternateContent)[] = [];
    ctx.r.readChildren((item) => {
        if (item.namespace === ctx.pmlNs) builds.push(readBuild(ctx, item));
        else if (isAlternate(item)) {
            if (depth >= MAX_BUILD_DEPTH) ctx.fail(`Build nesting exceeds ${MAX_BUILD_DEPTH}`);
            builds.push(
                readListAlternate(ctx, item, () => ({ builds: readBuilds(ctx, depth + 1) })),
            );
        }
    });
    return builds;
}

export function readTiming(ctx: SlideContext, tag: XmlStartTag): SlideTiming {
    let tnLst: readonly SlideTimeNode[] | undefined;
    let bldLst: readonly (SlideBuild | SlideBuildAlternateContent)[] | undefined;
    let extensions = ctx.modifiedExtensions();
    ctx.sequence(
        tag,
        ['tnLst', 'bldLst', 'extLst'],
        (child) => {
            if (child.name === 'tnLst') tnLst = readTimeNodes(ctx);
            else if (child.name === 'extLst') extensions = ctx.modifiedExtensions(child);
            else {
                const list = readBuilds(ctx, 0);
                if (!list.length) ctx.fail('Expected a build in <bldLst>');
                bldLst = list;
            }
        },
        { pmlOnly: true },
    );
    return { tnLst, bldLst, ...extensions };
}
