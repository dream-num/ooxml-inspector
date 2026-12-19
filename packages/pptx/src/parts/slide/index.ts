import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import {
    OFFICE_REL_NS,
    P188_NS,
    PRESENTATION_STRICT_NS,
    isPresentationNs,
} from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { PptxError } from '../../errors.js';
import { SlideContext } from '../common-slide/context.js';
import { readCommonSlideData } from '../common-slide/index.js';
import type { CommonSlideData } from '../common-slide/index.js';
import { readColorMappingOverride } from '../shared/color-map.js';
import type { ColorMappingOverride } from '../shared/color-map.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import type { SlideTiming } from '../shared/timing.js';
import {
    type SlideTransition,
    type SlideTransitionAlternateContent,
    readSlideSequence,
} from '../shared/transition.js';

/** 现代批注 Part 的显式关系（MS-PPTX §2.2.10）。 @public */
export interface CommentRelationshipExtension {
    readonly type: 'commentRel';
    readonly uri: string;
    readonly rId: string;
}

function readSlideExtensions(ctx: SlideContext) {
    return readExtLst<CommentRelationshipExtension>(
        ctx.r,
        ctx.pmlNs,
        ctx.code,
        ctx.path,
        (r, _tag, uri) => {
            if (uri.toUpperCase() !== '{6950BFC3-D8DA-4A85-94F7-54DA5524770B}') return undefined;
            let rId: string | undefined;
            r.readChildren((tag) => {
                if (rId !== undefined || tag.namespace !== P188_NS || tag.name !== 'commentRel')
                    ctx.fail('Expected a single p188:commentRel');
                rId = ctx.relId(tag, OFFICE_REL_NS);
                r.readChildren((child) => {
                    if (child.namespace === P188_NS) ctx.fail('Unexpected element in commentRel');
                });
            });
            return { type: 'commentRel', uri, rId: ctx.required(rId, 'commentRel') };
        },
    );
}

/** 幻灯片根级扩展条目。 @public */
export type SlideExtension = UnknownExtension | CommentRelationshipExtension;

/** 单页幻灯片（CT_Slide）的原始声明。 @public */
export interface SlidePart extends XmlPartModel {
    readonly cSld: CommonSlideData;
    readonly timing: SlideTiming | undefined;
    readonly transition: SlideTransition | SlideTransitionAlternateContent | undefined;
    readonly clrMapOvr: ColorMappingOverride | undefined;
    readonly showMasterSp: boolean | undefined;
    readonly showMasterPhAnim: boolean | undefined;
    readonly show: boolean | undefined;
    readonly extLst: readonly SlideExtension[];
    readonly extLstMod: boolean | undefined;
}

const order = ['cSld', 'clrMapOvr', 'transition', 'timing', 'extLst'];

export function parseSlidePart(part: Part): SlidePart {
    return parseSlidePartWithVariant(part).slide;
}

export function parseSlidePartWithVariant(part: Part): {
    readonly slide: SlidePart;
    readonly strict: boolean;
} {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ns = root.namespace;
        if (root.name !== 'sld' || !isPresentationNs(ns)) {
            throw new PptxError('INVALID_SLIDE', `Expected PresentationML <sld> in ${path}`, {
                path,
            });
        }
        const ctx = new SlideContext(r, ns, 'INVALID_SLIDE', path);
        const showMasterSp = ctx.bool(root, 'showMasterSp');
        const showMasterPhAnim = ctx.bool(root, 'showMasterPhAnim');
        const show = ctx.bool(root, 'show');
        let cSld: CommonSlideData | undefined;
        let clrMapOvr: ColorMappingOverride | undefined;
        let extLst: readonly SlideExtension[] = [];
        let extLstMod: boolean | undefined;
        const sequence = readSlideSequence(ctx, root, order, ['cSld'], (child) => {
            switch (child.name) {
                case 'cSld':
                    cSld = readCommonSlideData(ctx, child);
                    break;
                case 'clrMapOvr':
                    clrMapOvr = readColorMappingOverride(r, child, ctx.dmlNs, ctx.code, path);
                    break;
                case 'extLst':
                    extLstMod = ctx.bool(child, 'mod');
                    extLst = readSlideExtensions(ctx);
                    break;
                default:
                    r.skipElement();
            }
        });
        const slide = {
            ...createXmlPartBase(part, bytes, ctx.diagnostics()),
            cSld: ctx.required(cSld, '<cSld>'),
            ...sequence,
            clrMapOvr,
            showMasterSp,
            showMasterPhAnim,
            show,
            extLst,
            extLstMod,
        };
        return { slide, strict: ns === PRESENTATION_STRICT_NS };
    });
}
