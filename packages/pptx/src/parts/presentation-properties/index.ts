import {
    type DrawingColor,
    DrawingMlError,
    isDrawingColorTag,
    readDrawingColor,
    readDrawingColorElement,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { PRESENTATION_NS } from '../../common/namespace.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import type { SlideContext } from '../common-slide/context.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readSlideRoot } from '../shared/slide-root.js';

import {
    type PresentationPropertiesExtension,
    type ShowPropertiesExtension,
    readPropertiesExtensions,
    readShowExtensions,
} from './extensions.js';

export type { PresentationPropertiesExtension, ShowPropertiesExtension } from './extensions.js';

const printTargets = [
    'slides',
    'handouts1',
    'handouts2',
    'handouts3',
    'handouts4',
    'handouts6',
    'handouts9',
    'notes',
    'outline',
] as const;
const colorModes = ['bw', 'gray', 'clr'] as const;

/** 打印设置（p:prnPr）。 @public */
export interface PrintProperties {
    readonly prnWhat: (typeof printTargets)[number] | undefined;
    readonly clrMode: (typeof colorModes)[number] | undefined;
    readonly hiddenSlides: boolean | undefined;
    readonly scaleToFitPaper: boolean | undefined;
    readonly frameSlides: boolean | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** 放映方式。展台模式的 restart 以毫秒为单位。 @public */
export type SlideShowType =
    | { readonly type: 'present' }
    | { readonly type: 'browse'; readonly showScrollbar: boolean | undefined }
    | { readonly type: 'kiosk'; readonly restart: number | undefined };

/** 幻灯片选择声明，保留原始索引和自定义放映标识。 @public */
export type SlideListChoice =
    | { readonly type: 'sldAll' }
    | { readonly type: 'sldRg'; readonly st: number; readonly end: number }
    | { readonly type: 'custShow'; readonly id: number };

/** 放映设置（p:showPr），不补入默认模式或范围。 @public */
export interface ShowProperties {
    readonly loop: boolean | undefined;
    readonly showNarration: boolean | undefined;
    readonly showAnimation: boolean | undefined;
    readonly useTimings: boolean | undefined;
    readonly showType: SlideShowType | undefined;
    readonly slideList: SlideListChoice | undefined;
    readonly penClr: DrawingColor | undefined;
    readonly extLst: readonly ShowPropertiesExtension[];
}

/** 演示文稿属性（p:presentationPr）。Transitional 的网页发布设置可经 xmlDocument() 查看。 @public */
export interface PresentationPropertiesPart extends XmlPartModel {
    readonly prnPr: PrintProperties | undefined;
    readonly showPr: ShowProperties | undefined;
    readonly clrMru: readonly DrawingColor[] | undefined;
    readonly extLst: readonly PresentationPropertiesExtension[];
}

function readPrint(ctx: SlideContext, tag: XmlStartTag): PrintProperties {
    const prnWhat = ctx.enumAttr(tag, 'prnWhat', printTargets);
    const clrMode = ctx.enumAttr(tag, 'clrMode', colorModes);
    const hiddenSlides = ctx.bool(tag, 'hiddenSlides');
    const scaleToFitPaper = ctx.bool(tag, 'scaleToFitPaper');
    const frameSlides = ctx.bool(tag, 'frameSlides');
    let extLst: readonly UnknownExtension[] = [];
    ctx.sequence(
        tag,
        ['extLst'],
        () => {
            extLst = ctx.extensions();
        },
        { pmlOnly: true },
    );
    return { prnWhat, clrMode, hiddenSlides, scaleToFitPaper, frameSlides, extLst };
}

function unsigned(ctx: SlideContext, tag: XmlStartTag, name: string) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    return parseUnsignedInt(raw) ?? ctx.fail(`Invalid ${tag.name}/@${name}`);
}

function readShow(ctx: SlideContext, tag: XmlStartTag): ShowProperties {
    const loop = ctx.bool(tag, 'loop');
    const showNarration = ctx.bool(tag, 'showNarration');
    const showAnimation = ctx.bool(tag, 'showAnimation');
    const useTimings = ctx.bool(tag, 'useTimings');
    let showType: SlideShowType | undefined;
    let slideList: SlideListChoice | undefined;
    let penClr: DrawingColor | undefined;
    let extLst: readonly ShowPropertiesExtension[] = [];
    ctx.sequence(
        tag,
        ['#showType', '#slideList', 'penClr', 'extLst'],
        (child) => {
            const type = child.name;
            const required = (name: string) =>
                ctx.required(unsigned(ctx, child, name), `${type}/@${name}`);
            switch (type) {
                case 'present':
                    showType = { type };
                    break;
                case 'browse':
                    showType = { type, showScrollbar: ctx.bool(child, 'showScrollbar') };
                    break;
                case 'kiosk':
                    showType = { type, restart: unsigned(ctx, child, 'restart') };
                    break;
                case 'sldAll':
                    slideList = { type };
                    break;
                case 'sldRg':
                    slideList = { type, st: required('st'), end: required('end') };
                    break;
                case 'custShow':
                    slideList = { type, id: required('id') };
                    break;
                case 'penClr':
                    penClr = readDrawingColor(
                        ctx.r,
                        ctx.dmlNs,
                        'penClr',
                        'INVALID_DRAWING',
                        ctx.path,
                    );
                    return;
                case 'extLst':
                    extLst = readShowExtensions(ctx);
                    return;
            }
            ctx.sequence(child, [], () => {}, { pmlOnly: true });
        },
        {
            pmlOnly: true,
            classify: (child) => {
                if (['present', 'browse', 'kiosk'].includes(child.name)) return '#showType';
                if (['sldAll', 'sldRg', 'custShow'].includes(child.name)) return '#slideList';
            },
        },
    );
    return { loop, showNarration, showAnimation, useTimings, showType, slideList, penClr, extLst };
}

function readRecentColors(ctx: SlideContext) {
    const colors: DrawingColor[] = [];
    ctx.r.readChildren((tag) => {
        if (tag.namespace !== ctx.dmlNs && tag.namespace !== ctx.pmlNs) return;
        if (!isDrawingColorTag(tag, ctx.dmlNs)) ctx.fail(`Unexpected <${tag.name}> in <clrMru>`);
        colors.push(readDrawingColorElement(ctx.r, tag, ctx.dmlNs, 'INVALID_DRAWING', ctx.path));
    });
    return colors;
}

export function parsePresentationPropertiesPart(part: Part): PresentationPropertiesPart {
    try {
        return readSlideRoot(part, 'presentationPr', (ctx, root) => {
            let prnPr: PrintProperties | undefined;
            let showPr: ShowProperties | undefined;
            let clrMru: readonly DrawingColor[] | undefined;
            let extLst: readonly PresentationPropertiesExtension[] = [];
            const order = ['prnPr', 'showPr', 'clrMru', 'extLst'];
            if (ctx.pmlNs === PRESENTATION_NS) order.unshift('htmlPubPr', 'webPr');
            ctx.sequence(
                root,
                order,
                (child) => {
                    switch (child.name) {
                        case 'prnPr':
                            prnPr = readPrint(ctx, child);
                            break;
                        case 'showPr':
                            showPr = readShow(ctx, child);
                            break;
                        case 'clrMru':
                            clrMru = readRecentColors(ctx);
                            break;
                        case 'extLst':
                            extLst = readPropertiesExtensions(ctx);
                            break;
                    }
                },
                { pmlOnly: true },
            );
            return { prnPr, showPr, clrMru, extLst };
        });
    } catch (cause) {
        if (!(cause instanceof DrawingMlError)) throw cause;
        throw new PptxError('INVALID_PRESENTATION_PROPERTIES', cause.message, {
            path: part.path,
            cause,
        });
    }
}
