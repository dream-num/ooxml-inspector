import {
    isDrawingColorTag,
    isDrawingFillTag,
    readDrawingColorElement,
    readDrawingEffectList,
    readDrawingFill,
} from '@ooxml-inspector/drawingml';
import type { DrawingColor, DrawingEffectList, DrawingFill } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { SlideContext } from './context.js';
import { BLACK_WHITE_MODES } from './types.js';
import type { CommonSlideExtension, SlideBackground } from './types.js';

export function readBackground(ctx: SlideContext, tag: XmlStartTag): SlideBackground {
    const { r, dmlNs, path } = ctx;
    const bwMode = ctx.enumAttr(tag, 'bwMode', BLACK_WHITE_MODES);
    let bg: SlideBackground | undefined;
    r.readChildren((child) => {
        if (child.namespace !== ctx.pmlNs && child.namespace !== dmlNs) return;
        if (bg || child.namespace !== ctx.pmlNs)
            ctx.fail('Expected exactly one bgPr or bgRef in <bg>');
        if (child.name === 'bgRef') {
            const idx = ctx.required(ctx.idx(child), 'bgRef/@idx');
            let color: DrawingColor | undefined;
            r.readChildren((item) => {
                if (item.namespace !== dmlNs && item.namespace !== ctx.pmlNs) return;
                if (color || !isDrawingColorTag(item, dmlNs))
                    ctx.fail(`Unexpected <${item.name}> in <bgRef>`);
                color = readDrawingColorElement(r, item, dmlNs, 'INVALID_DRAWING', path);
            });
            bg = { type: 'bgRef', bwMode, idx, color };
        } else if (child.name === 'bgPr') {
            const shadeToTitle = ctx.bool(child, 'shadeToTitle');
            let effectLst: DrawingEffectList | undefined;
            let fill: DrawingFill | undefined;
            let extLst: readonly CommonSlideExtension[] = [];
            ctx.sequence(
                child,
                ['#fill', '#effect', 'extLst'],
                (item, key) => {
                    if (key === '#fill')
                        fill = readDrawingFill(r, item, dmlNs, 'INVALID_DRAWING', path);
                    else if (key === '#effect' && item.name === 'effectLst')
                        effectLst = readDrawingEffectList(r, dmlNs, 'INVALID_DRAWING', path);
                    else if (key === 'extLst') extLst = ctx.extensions();
                },
                {
                    required: ['#fill'],
                    classify: (item) => {
                        if (isDrawingFillTag(item, dmlNs)) return '#fill';
                        if (
                            item.namespace === dmlNs &&
                            (item.name === 'effectLst' || item.name === 'effectDag')
                        )
                            return '#effect';
                    },
                },
            );
            bg = {
                type: 'bgPr',
                bwMode,
                shadeToTitle,
                effectLst,
                fill: ctx.required(fill, 'fill in <bgPr>'),
                extLst,
            };
        } else ctx.fail(`Unexpected <${child.name}> in <bg>`);
    });
    return ctx.required(bg, 'bgPr or bgRef in <bg>');
}
