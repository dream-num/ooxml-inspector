import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { PRESENTATION_STRICT_NS, isPresentationNs } from '../../common/namespace.js';
import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { PptxError } from '../../errors.js';
import { SlideContext } from '../common-slide/context.js';
import { readCommonSlideData } from '../common-slide/index.js';
import type { CommonSlideData } from '../common-slide/index.js';
import { readColorMappingOverride } from '../shared/color-map.js';
import type { ColorMappingOverride } from '../shared/color-map.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** 幻灯片根级扩展条目。 @public */
export type SlideExtension = UnknownExtension;

/** 单页幻灯片（CT_Slide）的原始声明。 @public */
export interface SlidePart extends XmlPartModel {
    readonly cSld: CommonSlideData;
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
        let extensions = ctx.modifiedExtensions();
        let last = -1;
        r.readChildren((child) => {
            if (child.namespace !== ns) return;
            const stage = order.indexOf(child.name);
            if (stage <= last)
                ctx.fail(`Unexpected, duplicate or out-of-order <${child.name}> in <sld>`);
            if (last === -1 && stage !== 0) ctx.fail('Missing required <cSld>');
            last = stage;
            switch (child.name) {
                case 'cSld':
                    cSld = readCommonSlideData(r, child, ns, ctx.code, path);
                    break;
                case 'clrMapOvr':
                    clrMapOvr = readColorMappingOverride(r, child, ctx.dmlNs, ctx.code, path);
                    break;
                case 'extLst':
                    extensions = ctx.modifiedExtensions(child);
                    break;
                default:
                    r.skipElement();
            }
        });
        const slide = {
            path,
            rawPart: part,
            diagnostics: EMPTY_DIAGNOSTICS,
            xmlDocument: createLazyXmlDocument(bytes),
            cSld: ctx.required(cSld, '<cSld>'),
            clrMapOvr,
            showMasterSp,
            showMasterPhAnim,
            show,
            ...extensions,
        };
        return { slide, strict: ns === PRESENTATION_STRICT_NS };
    });
}
