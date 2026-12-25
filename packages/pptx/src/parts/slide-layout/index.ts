import type { Part } from '@ooxml-inspector/opc';
import type { XmlPartModel } from '../../common/part-base.js';
import { readCommonSlideData } from '../common-slide/index.js';
import type { CommonSlideData } from '../common-slide/index.js';
import { readColorMappingOverride } from '../shared/color-map.js';
import type { ColorMappingOverride } from '../shared/color-map.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { type GuideListExtension, readMasterExtensions } from '../shared/guides.js';
import { readHeaderFooter } from '../shared/header-footer.js';
import type { SlideHeaderFooter } from '../shared/header-footer.js';
import { readSlideRootWithVariant } from '../shared/slide-root.js';
import type { SlideTiming } from '../shared/timing.js';
import {
    type SlideTransition,
    type SlideTransitionAlternateContent,
    readSlideSequence,
} from '../shared/transition.js';

const LAYOUT_TYPES = [
    'title',
    'tx',
    'twoColTx',
    'tbl',
    'txAndChart',
    'chartAndTx',
    'dgm',
    'chart',
    'txAndClipArt',
    'clipArtAndTx',
    'titleOnly',
    'blank',
    'txAndObj',
    'objAndTx',
    'objOnly',
    'obj',
    'txAndMedia',
    'mediaAndTx',
    'objOverTx',
    'txOverObj',
    'txAndTwoObj',
    'twoObjAndTx',
    'twoObjOverTx',
    'fourObj',
    'vertTx',
    'clipArtAndVertTx',
    'vertTitleAndTx',
    'vertTitleAndTxOverChart',
    'twoObj',
    'objAndTwoObj',
    'twoObjAndObj',
    'cust',
    'secHead',
    'twoTxTwoObj',
    'objTx',
    'picTx',
] as const;

/** 幻灯片版式类型（ST_SlideLayoutType）。 @public */
export type SlideLayoutType = (typeof LAYOUT_TYPES)[number];
/** 版式根级扩展条目。 @public */
export type SlideLayoutExtension = UnknownExtension | GuideListExtension<'sldGuideLst'>;

/** 幻灯片版式（CT_SlideLayout）的原始声明。 @public */
export interface SlideLayoutPart extends XmlPartModel {
    readonly cSld: CommonSlideData;
    readonly timing: SlideTiming | undefined;
    readonly transition: SlideTransition | SlideTransitionAlternateContent | undefined;
    readonly clrMapOvr: ColorMappingOverride | undefined;
    readonly hf: SlideHeaderFooter | undefined;
    readonly showMasterSp: boolean | undefined;
    readonly showMasterPhAnim: boolean | undefined;
    readonly matchingName: string | undefined;
    readonly type: SlideLayoutType | undefined;
    readonly preserve: boolean | undefined;
    readonly userDrawn: boolean | undefined;
    readonly extLst: readonly SlideLayoutExtension[];
    readonly extLstMod: boolean | undefined;
}

const order = ['cSld', 'clrMapOvr', 'transition', 'timing', 'hf', 'extLst'];

export function parseSlideLayoutPart(part: Part): SlideLayoutPart {
    return parseSlideLayoutPartWithVariant(part).model;
}

export function parseSlideLayoutPartWithVariant(part: Part): {
    model: SlideLayoutPart;
    strict: boolean;
} {
    return readSlideRootWithVariant(part, 'sldLayout', (ctx, root) => {
        const { r, pmlNs, code, path } = ctx;
        const showMasterSp = ctx.bool(root, 'showMasterSp');
        const showMasterPhAnim = ctx.bool(root, 'showMasterPhAnim');
        const matchingName = root.attr('matchingName');
        const type = ctx.enumAttr(root, 'type', LAYOUT_TYPES);
        const preserve = ctx.bool(root, 'preserve');
        const userDrawn = ctx.bool(root, 'userDrawn');
        let cSld: CommonSlideData | undefined;
        let clrMapOvr: ColorMappingOverride | undefined;
        let hf: SlideHeaderFooter | undefined;
        let extensions = readMasterExtensions(ctx, 'sldLayout');
        const sequence = readSlideSequence(ctx, root, order, ['cSld'], (child) => {
            switch (child.name) {
                case 'cSld':
                    cSld = readCommonSlideData(ctx, child);
                    break;
                case 'clrMapOvr':
                    clrMapOvr = readColorMappingOverride(r, child, ctx.dmlNs, code, path);
                    break;
                case 'hf':
                    hf = readHeaderFooter(ctx, child);
                    break;
                case 'extLst':
                    extensions = readMasterExtensions(ctx, 'sldLayout', child);
                    break;
                default:
                    r.skipElement();
            }
        });
        return {
            cSld: ctx.required(cSld, '<cSld>'),
            ...sequence,
            clrMapOvr,
            hf,
            showMasterSp,
            showMasterPhAnim,
            matchingName,
            type,
            preserve,
            userDrawn,
            ...extensions,
        };
    });
}
