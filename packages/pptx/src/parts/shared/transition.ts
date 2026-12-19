import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseUnsignedInt, trimXmlWs } from '../../common/xml-attr.js';
import type { SlideContext } from '../common-slide/context.js';
import { MC_NS, checkBranchAttributes, isAlternate, readRequires } from './alternate.js';
import type { UnknownExtension } from './ext-lst.js';

import { P14_NS, timeOffset } from './p14.js';
import { type SlideTiming, readTiming } from './timing.js';
const sides = ['l', 'u', 'r', 'd'] as const;
const corners = ['lu', 'ru', 'ld', 'rd'] as const;
type Side = (typeof sides)[number];
type Corner = (typeof corners)[number];

/** CT_SlideTransition 中互斥的标准切换效果，省略的参数不补默认值。 @public */
export type SlideTransitionEffect =
    | {
          readonly type:
              | 'circle'
              | 'dissolve'
              | 'diamond'
              | 'newsflash'
              | 'plus'
              | 'random'
              | 'wedge';
      }
    | { readonly type: 'cut' | 'fade'; readonly thruBlk: boolean | undefined }
    | {
          readonly type: 'blinds' | 'checker' | 'comb' | 'randomBar';
          readonly dir: 'horz' | 'vert' | undefined;
      }
    | { readonly type: 'cover' | 'pull'; readonly dir: Side | Corner | undefined }
    | { readonly type: 'push' | 'wipe'; readonly dir: Side | undefined }
    | { readonly type: 'strips'; readonly dir: Corner | undefined }
    | {
          readonly type: 'split';
          readonly orient: 'horz' | 'vert' | undefined;
          readonly dir: 'in' | 'out' | undefined;
      }
    | { readonly type: 'wheel'; readonly spokes: number | undefined }
    | { readonly type: 'zoom'; readonly dir: 'in' | 'out' | undefined };

/** 切换声音操作。只记录嵌入关系 ID，不访问声音文件。 @public */
export type SlideTransitionSoundAction =
    | { readonly type: 'endSnd' }
    | {
          readonly type: 'stSnd';
          readonly loop: boolean | undefined;
          readonly snd: { readonly embed: string; readonly name: string | undefined };
      };

/** 幻灯片、版式或母版直接声明的切换。 @public */
export interface SlideTransition {
    readonly type: 'transition';
    readonly spd: 'slow' | 'med' | 'fast' | undefined;
    readonly advClick: boolean | undefined;
    /** 自动换页等待时间，单位为毫秒。 */
    readonly advTm: number | undefined;
    /** p14:dur 原始时长，保留单位与小数。 */
    readonly dur: string | undefined;
    readonly effect: SlideTransitionEffect | undefined;
    readonly sndAc: SlideTransitionSoundAction | undefined;
    readonly extLstMod: boolean | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** 包裹切换的兼容分支。缺少回退与回退中无切换分别保留。 @public */
export interface SlideTransitionAlternateContent {
    readonly type: 'alternateContent';
    readonly choices: readonly {
        readonly requires: string;
        readonly requiresNamespaces: readonly string[];
        readonly transition: SlideTransition | undefined;
    }[];
    readonly fallback: { readonly transition: SlideTransition | undefined } | undefined;
}

function unsigned(ctx: SlideContext, tag: XmlStartTag, name: string) {
    const raw = tag.attr(name);
    return raw === undefined
        ? undefined
        : (parseUnsignedInt(raw) ?? ctx.fail(`Invalid ${tag.name}/@${name}`));
}

function effect(ctx: SlideContext, tag: XmlStartTag): SlideTransitionEffect {
    const type = tag.name;
    ctx.sequence(tag, [], () => {}, { pmlOnly: true });
    switch (type) {
        case 'circle':
        case 'dissolve':
        case 'diamond':
        case 'newsflash':
        case 'plus':
        case 'random':
        case 'wedge':
            return { type };
        case 'fade':
        case 'cut':
            return { type, thruBlk: ctx.bool(tag, 'thruBlk') };
        case 'blinds':
        case 'comb':
        case 'checker':
        case 'randomBar':
            return { type, dir: ctx.enumAttr(tag, 'dir', ['horz', 'vert']) };
        case 'pull':
        case 'cover':
            return { type, dir: ctx.enumAttr(tag, 'dir', [...sides, ...corners]) };
        case 'wipe':
        case 'push':
            return { type, dir: ctx.enumAttr(tag, 'dir', sides) };
        case 'strips':
            return { type, dir: ctx.enumAttr(tag, 'dir', corners) };
        case 'split':
            return {
                type,
                orient: ctx.enumAttr(tag, 'orient', ['horz', 'vert']),
                dir: ctx.enumAttr(tag, 'dir', ['in', 'out']),
            };
        case 'wheel':
            return { type, spokes: unsigned(ctx, tag, 'spokes') };
        case 'zoom':
            return { type, dir: ctx.enumAttr(tag, 'dir', ['in', 'out']) };
        default:
            return ctx.fail(`Unknown transition effect <${type}>`);
    }
}

function sound(ctx: SlideContext, tag: XmlStartTag): SlideTransitionSoundAction {
    let action: SlideTransitionSoundAction | undefined;
    ctx.sequence(
        tag,
        ['#action'],
        (child) => {
            if (child.name === 'endSnd') {
                ctx.sequence(child, [], () => {}, { pmlOnly: true });
                action = { type: 'endSnd' };
            } else if (child.name === 'stSnd') {
                const loop = ctx.bool(child, 'loop');
                ctx.sequence(
                    child,
                    ['snd'],
                    (snd) => {
                        const embed = snd.attr('embed', ctx.relNs);
                        if (!embed || !trimXmlWs(embed)) ctx.fail('Missing snd/@r:embed');
                        ctx.sequence(snd, [], () => {}, { pmlOnly: true });
                        action = { type: 'stSnd', loop, snd: { embed, name: snd.attr('name') } };
                    },
                    { pmlOnly: true, required: ['snd'] },
                );
            } else ctx.fail(`Unexpected <${child.name}> in sndAc`);
        },
        { pmlOnly: true, classify: () => '#action', required: ['#action'] },
    );
    return ctx.required(action, 'sound action');
}

function readTransition(ctx: SlideContext, tag: XmlStartTag): SlideTransition {
    const spd = ctx.enumAttr(tag, 'spd', ['slow', 'med', 'fast']);
    const advClick = ctx.bool(tag, 'advClick');
    const advTm = unsigned(ctx, tag, 'advTm');
    const dur = timeOffset(ctx, tag.attr('dur', P14_NS), 'p14:dur');
    let declared: SlideTransitionEffect | undefined;
    let sndAc: SlideTransitionSoundAction | undefined;
    let extensions = ctx.modifiedExtensions();
    ctx.sequence(
        tag,
        ['#effect', 'sndAc', 'extLst'],
        (child, key) => {
            if (key === '#effect') declared = effect(ctx, child);
            else if (key === 'sndAc') sndAc = sound(ctx, child);
            else extensions = ctx.modifiedExtensions(child);
        },
        {
            pmlOnly: true,
            classify: (child) =>
                child.name === 'sndAc' || child.name === 'extLst' ? child.name : '#effect',
        },
    );
    return {
        type: 'transition',
        spd,
        advClick,
        advTm,
        dur,
        effect: declared,
        sndAc,
        ...extensions,
    };
}

/** 根级 MCE 还可能承载未建模的时间线等内容，只在发现直接切换后校验包装。 */
function readTransitionAlternate(
    ctx: SlideContext,
    tag: XmlStartTag,
    order: readonly string[],
): SlideTransitionAlternateContent | undefined {
    if (!isAlternate(tag)) return undefined;
    let invalidChild: string | undefined;
    const branches: { tag: XmlStartTag; transition: SlideTransition | undefined }[] = [];
    ctx.r.readChildren((branch) => {
        if (branch.namespace !== MC_NS && branch.namespace !== ctx.pmlNs) return;
        let transition: SlideTransition | undefined;
        if (
            branch.namespace === MC_NS &&
            (branch.name === 'Choice' || branch.name === 'Fallback')
        ) {
            let last = -1;
            ctx.r.readChildren((item) => {
                if (item.namespace !== ctx.pmlNs) return;
                const position = order.indexOf(item.name);
                if (position <= last) invalidChild ??= item.name;
                last = position;
                if (item.name !== 'transition') return;
                if (invalidChild) ctx.fail(`Unexpected <${invalidChild}> in transition branch`);
                transition = readTransition(ctx, item);
            });
        }
        branches.push({ tag: branch, transition });
    });
    if (!branches.some((branch) => branch.transition)) return undefined;
    if (invalidChild) ctx.fail(`Unexpected <${invalidChild}> in transition branch`);
    checkBranchAttributes(ctx, tag);
    const choices: SlideTransitionAlternateContent['choices'][number][] = [];
    let fallback: SlideTransitionAlternateContent['fallback'];
    for (const { tag: branch, transition } of branches) {
        if (branch.namespace !== MC_NS) ctx.fail(`Unexpected <${branch.name}> in AlternateContent`);
        checkBranchAttributes(ctx, branch);
        if (branch.name === 'Choice' && !fallback)
            choices.push({ ...readRequires(ctx, branch), transition });
        else if (branch.name === 'Fallback' && choices.length && !fallback)
            fallback = { transition };
        else ctx.fail(`Unexpected mc:${branch.name} in transition`);
    }
    return { type: 'alternateContent', choices, fallback };
}

/** 三类根元素共享的切换与时间线位置，切换直接声明与 MCE 包装互斥。 */
export function readSlideSequence(
    ctx: SlideContext,
    root: XmlStartTag,
    order: readonly string[],
    required: readonly string[],
    read: (child: XmlStartTag) => void,
) {
    let transition: SlideTransition | SlideTransitionAlternateContent | undefined;
    let timing: SlideTiming | undefined;
    ctx.sequence(
        root,
        order,
        (child) => {
            if (child.name === 'transition') transition = readTransition(ctx, child);
            else if (child.name === 'timing') timing = readTiming(ctx, child);
            else read(child);
        },
        {
            pmlOnly: true,
            required,
            readForeign(tag) {
                const alternate = readTransitionAlternate(ctx, tag, order);
                if (!alternate) return undefined;
                transition = alternate;
                return 'transition';
            },
        },
    );
    return { transition, timing };
}
