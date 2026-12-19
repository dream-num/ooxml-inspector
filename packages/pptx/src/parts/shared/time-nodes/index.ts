import { DrawingMlError, parseDrawingPercentage } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { PptxError } from '../../../errors.js';
import type { SlideContext } from '../../common-slide/context.js';
import { isAlternate, readListAlternate } from '../alternate.js';
import {
    type SlideTimeCondition,
    type SlideTimeIteration,
    condition,
    conditions,
    iteration,
} from './conditions.js';
import { type SlideTimeTarget, readTarget } from './target.js';
import {
    type SlideCommonBehavior,
    type SlideCommonMediaNode,
    type SlideCommonTimeNode,
    type SlideTimeNode,
    behaviorTypes,
    nodeTypes,
    presets,
} from './types.js';
import { int, percent, time, uint } from './values.js';
import {
    type SlideAnimationKeyframe,
    type SlideAnimationValue,
    readKeyframes,
    readVariant,
} from './variant.js';

const MAX_TIME_DEPTH = 32;

function common(ctx: SlideContext, tag: XmlStartTag, depth: number): SlideCommonTimeNode {
    const attrs = {
        id: uint(ctx, tag, 'id'),
        presetID: int(ctx, tag, 'presetID'),
        presetClass: ctx.enumAttr(tag, 'presetClass', presets),
        presetSubtype: int(ctx, tag, 'presetSubtype'),
        dur: time(ctx, tag, 'dur'),
        repeatCount: time(ctx, tag, 'repeatCount'),
        repeatDur: time(ctx, tag, 'repeatDur'),
        spd: percent(ctx, tag, 'spd', parseDrawingPercentage),
        accel: percent(ctx, tag, 'accel'),
        decel: percent(ctx, tag, 'decel'),
        autoRev: ctx.bool(tag, 'autoRev'),
        restart: ctx.enumAttr(tag, 'restart', ['always', 'whenNotActive', 'never']),
        fill: ctx.enumAttr(tag, 'fill', ['remove', 'freeze', 'hold', 'transition']),
        syncBehavior: ctx.enumAttr(tag, 'syncBehavior', ['canSlip', 'locked']),
        tmFilter: tag.attr('tmFilter'),
        evtFilter: tag.attr('evtFilter'),
        display: ctx.bool(tag, 'display'),
        masterRel: ctx.enumAttr(tag, 'masterRel', ['sameClick', 'lastClick', 'nextClick']),
        bldLvl: int(ctx, tag, 'bldLvl'),
        grpId: uint(ctx, tag, 'grpId'),
        afterEffect: ctx.bool(tag, 'afterEffect'),
        nodeType: ctx.enumAttr(tag, 'nodeType', nodeTypes),
        nodePh: ctx.bool(tag, 'nodePh'),
    };
    let stCondLst: readonly SlideTimeCondition[] | undefined;
    let endCondLst: readonly SlideTimeCondition[] | undefined;
    let endSync: SlideTimeCondition | undefined;
    let iterate: SlideTimeIteration | undefined;
    let childTnLst: readonly SlideTimeNode[] | undefined;
    let subTnLst: readonly SlideTimeNode[] | undefined;
    ctx.sequence(
        tag,
        ['stCondLst', 'endCondLst', 'endSync', 'iterate', 'childTnLst', 'subTnLst'],
        (child) => {
            switch (child.name) {
                case 'stCondLst':
                    stCondLst = conditions(ctx, child);
                    break;
                case 'endCondLst':
                    endCondLst = conditions(ctx, child);
                    break;
                case 'endSync':
                    endSync = condition(ctx, child);
                    break;
                case 'iterate':
                    iterate = iteration(ctx, child);
                    break;
                case 'childTnLst':
                    childTnLst = nodes(ctx, depth + 1);
                    break;
                case 'subTnLst':
                    subTnLst = nodes(ctx, depth + 1);
                    break;
            }
        },
        { pmlOnly: true },
    );
    return { ...attrs, stCondLst, endCondLst, endSync, iterate, childTnLst, subTnLst };
}

function readAttributeNames(ctx: SlideContext) {
    const names: string[] = [];
    ctx.r.readChildren((tag) => {
        if (tag.namespace !== ctx.pmlNs) return;
        if (tag.name !== 'attrName') ctx.fail(`Unexpected <${tag.name}> in <attrNameLst>`);
        names.push(ctx.r.readSimpleText() ?? ctx.fail('Invalid <attrName> content'));
    });
    if (!names.length) ctx.fail('Missing <attrName>');
    return names;
}

function readBehaviorOrMediaChildren(ctx: SlideContext, tag: XmlStartTag, depth: number) {
    let cTn: SlideCommonTimeNode | undefined;
    let tgtEl: SlideTimeTarget | undefined;
    let attrNameLst: readonly string[] | undefined;
    const order = tag.name === 'cBhvr' ? ['cTn', 'tgtEl', 'attrNameLst'] : ['cTn', 'tgtEl'];
    ctx.sequence(
        tag,
        order,
        (child) => {
            if (child.name === 'cTn') cTn = common(ctx, child, depth);
            else if (child.name === 'tgtEl') tgtEl = readTarget(ctx, child);
            else attrNameLst = readAttributeNames(ctx);
        },
        { required: ['cTn', 'tgtEl'], pmlOnly: true },
    );
    return { cTn: ctx.required(cTn, '<cTn>'), tgtEl: ctx.required(tgtEl, '<tgtEl>'), attrNameLst };
}

function behavior(ctx: SlideContext, tag: XmlStartTag, depth: number): SlideCommonBehavior {
    return {
        additive: ctx.enumAttr(tag, 'additive', ['base', 'sum', 'repl', 'mult', 'none']),
        accumulate: ctx.enumAttr(tag, 'accumulate', ['none', 'always']),
        xfrmType: ctx.enumAttr(tag, 'xfrmType', ['pt', 'img']),
        from: tag.attr('from'),
        to: tag.attr('to'),
        by: tag.attr('by'),
        rctx: tag.attr('rctx'),
        override: ctx.enumAttr(tag, 'override', ['normal', 'childStyle']),
        ...readBehaviorOrMediaChildren(ctx, tag, depth),
    };
}

function media(ctx: SlideContext, tag: XmlStartTag, depth: number): SlideCommonMediaNode {
    const vol = percent(ctx, tag, 'vol');
    const mute = ctx.bool(tag, 'mute');
    const numSld = uint(ctx, tag, 'numSld');
    const showWhenStopped = ctx.bool(tag, 'showWhenStopped');
    const { cTn, tgtEl } = readBehaviorOrMediaChildren(ctx, tag, depth);
    return { vol, mute, numSld, showWhenStopped, cTn, tgtEl };
}

const payloads: Record<(typeof behaviorTypes)[number], readonly string[]> = {
    anim: ['tavLst'],
    animClr: ['by', 'from', 'to'],
    animEffect: ['progress'],
    animMotion: ['by', 'from', 'to', 'rCtr'],
    animRot: [],
    animScale: ['by', 'from', 'to'],
    cmd: [],
    set: ['to'],
};

function node(ctx: SlideContext, tag: XmlStartTag, depth: number): SlideTimeNode {
    const type = tag.name;
    if (type === 'par' || type === 'excl' || type === 'seq') {
        const concurrent = type === 'seq' ? ctx.bool(tag, 'concurrent') : undefined;
        const prevAc =
            type === 'seq' ? ctx.enumAttr(tag, 'prevAc', ['none', 'skipTimed']) : undefined;
        const nextAc = type === 'seq' ? ctx.enumAttr(tag, 'nextAc', ['none', 'seek']) : undefined;
        let cTn: SlideCommonTimeNode | undefined;
        let prevCondLst: readonly SlideTimeCondition[] | undefined;
        let nextCondLst: readonly SlideTimeCondition[] | undefined;
        ctx.sequence(
            tag,
            type === 'seq' ? ['cTn', 'prevCondLst', 'nextCondLst'] : ['cTn'],
            (child) => {
                if (child.name === 'cTn') cTn = common(ctx, child, depth);
                else if (child.name === 'prevCondLst') prevCondLst = conditions(ctx, child);
                else nextCondLst = conditions(ctx, child);
            },
            { required: ['cTn'], pmlOnly: true },
        );
        const value = ctx.required(cTn, '<cTn>');
        return type === 'seq'
            ? { type, cTn: value, concurrent, prevAc, nextAc, prevCondLst, nextCondLst }
            : { type, cTn: value };
    }
    if (type === 'audio' || type === 'video') {
        const flag = ctx.bool(tag, type === 'audio' ? 'isNarration' : 'fullScrn');
        let data: SlideCommonMediaNode | undefined;
        ctx.sequence(
            tag,
            ['cMediaNode'],
            (child) => {
                data = media(ctx, child, depth);
            },
            { required: ['cMediaNode'], pmlOnly: true },
        );
        const cMediaNode = ctx.required(data, '<cMediaNode>');
        return type === 'audio'
            ? { type, cMediaNode, isNarration: flag }
            : { type, cMediaNode, fullScrn: flag };
    }
    const kind =
        behaviorTypes.find((k) => k === type) ?? ctx.fail(`Unexpected time node <${type}>`);
    const calcmode =
        kind === 'anim' ? ctx.enumAttr(tag, 'calcmode', ['discrete', 'lin', 'fmla']) : undefined;
    const valueType =
        kind === 'anim' ? ctx.enumAttr(tag, 'valueType', ['str', 'num', 'clr']) : undefined;
    const transition =
        kind === 'animEffect' ? ctx.enumAttr(tag, 'transition', ['in', 'out', 'none']) : undefined;
    let tavLst: readonly SlideAnimationKeyframe[] | undefined;
    let progress: SlideAnimationValue | undefined;
    let to: SlideAnimationValue | undefined;
    let cBhvr: SlideCommonBehavior | undefined;
    ctx.sequence(
        tag,
        ['cBhvr', ...payloads[kind]],
        (child) => {
            if (child.name === 'cBhvr') cBhvr = behavior(ctx, child, depth);
            else if (child.name === 'tavLst') tavLst = readKeyframes(ctx);
            else if (child.name === 'progress') progress = readVariant(ctx, child);
            else if (kind === 'set' && child.name === 'to') to = readVariant(ctx, child);
            else ctx.r.skipElement();
        },
        { required: ['cBhvr'], pmlOnly: true },
    );
    const commonBehavior = ctx.required(cBhvr, '<cBhvr>');
    switch (kind) {
        case 'set':
            return { type: kind, cBhvr: commonBehavior, to };
        case 'anim':
            return {
                type: kind,
                cBhvr: commonBehavior,
                by: tag.attr('by'),
                from: tag.attr('from'),
                to: tag.attr('to'),
                calcmode,
                valueType,
                tavLst,
            };
        case 'animEffect':
            return {
                type: kind,
                cBhvr: commonBehavior,
                filter: tag.attr('filter'),
                prLst: tag.attr('prLst'),
                transition,
                progress,
            };
        default:
            return { type: kind, cBhvr: commonBehavior };
    }
}

function nodes(ctx: SlideContext, depth: number, branch = false): readonly SlideTimeNode[] {
    if (depth > MAX_TIME_DEPTH) ctx.fail(`Time node nesting exceeds ${MAX_TIME_DEPTH}`);
    const list: SlideTimeNode[] = [];
    ctx.r.readChildren((child) => {
        if (child.namespace === ctx.pmlNs) list.push(node(ctx, child, depth));
        else if (isAlternate(child))
            list.push(
                readListAlternate(ctx, child, () => ({ nodes: nodes(ctx, depth + 1, true) })),
            );
    });
    if (!branch && !list.length) ctx.fail('Expected a time node');
    return list;
}

export function readTimeNodes(ctx: SlideContext): readonly SlideTimeNode[] {
    try {
        return nodes(ctx, 1);
    } catch (cause) {
        if (!(cause instanceof DrawingMlError)) throw cause;
        throw new PptxError(ctx.code, cause.message, { path: ctx.path, cause });
    }
}
