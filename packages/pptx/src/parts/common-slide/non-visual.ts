import {
    type DrawingMedia,
    readDrawingMedia,
    readNonVisualDrawingProps,
} from '@ooxml-inspector/drawingml';
import type { DrawingNonVisualProps } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { readCustomerDataList } from '../shared/customer-data.js';
import type { SlideContext } from './context.js';
import { readAppExtensions } from './extensions.js';
import { PLACEHOLDER_TYPES } from './types.js';
import type { NonVisualAppProps, Placeholder } from './types.js';

const MEDIA = new Set(['audioCd', 'wavAudioFile', 'audioFile', 'videoFile', 'quickTimeFile']);

function readPlaceholder(ctx: SlideContext, tag: XmlStartTag): Placeholder {
    const type = ctx.enumAttr(tag, 'type', PLACEHOLDER_TYPES);
    const orient = ctx.enumAttr(tag, 'orient', ['horz', 'vert']);
    const sz = ctx.enumAttr(tag, 'sz', ['full', 'half', 'quarter']);
    const idx = ctx.idx(tag);
    const hasCustomPrompt = ctx.bool(tag, 'hasCustomPrompt');
    let extensions = ctx.modifiedExtensions();
    ctx.sequence(tag, ['extLst'], (child) => {
        extensions = ctx.modifiedExtensions(child);
    });
    return { type, orient, sz, idx, hasCustomPrompt, ...extensions };
}

function readAppProps(ctx: SlideContext, tag: XmlStartTag): NonVisualAppProps {
    const isPhoto = ctx.bool(tag, 'isPhoto');
    const userDrawn = ctx.bool(tag, 'userDrawn');
    let custDataLst: NonVisualAppProps['custDataLst'];
    let media: DrawingMedia | undefined;
    let ph: Placeholder | undefined;
    let extLst: NonVisualAppProps['extLst'] = [];
    ctx.sequence(
        tag,
        ['ph', '#media', 'custDataLst', 'extLst'],
        (child, key) => {
            if (key === 'ph') ph = readPlaceholder(ctx, child);
            else if (key === '#media')
                media = readDrawingMedia(ctx.r, child, ctx.dmlNs, 'INVALID_DRAWING', ctx.path);
            else if (key === 'custDataLst') custDataLst = readCustomerDataList(ctx);
            else if (key === 'extLst') extLst = readAppExtensions(ctx);
        },
        {
            classify: (child) =>
                child.namespace === ctx.dmlNs && MEDIA.has(child.name) ? '#media' : undefined,
        },
    );
    return { isPhoto, userDrawn, ph, media, custDataLst, extLst };
}

export interface NonVisual<T> {
    cNvPr: DrawingNonVisualProps;
    props: T;
    nvPr: NonVisualAppProps;
}

export function readNonVisual<T>(
    ctx: SlideContext,
    tag: XmlStartTag,
    second: string,
    readProps: (...args: Parameters<typeof readNonVisualDrawingProps>) => T,
): NonVisual<T> {
    let cNvPr: DrawingNonVisualProps | undefined;
    let props: T | undefined;
    let nvPr: NonVisualAppProps | undefined;
    const order = ['cNvPr', second, 'nvPr'];
    ctx.sequence(
        tag,
        order,
        (child, key) => {
            if (key === 'cNvPr')
                cNvPr = readNonVisualDrawingProps(
                    ctx.r,
                    child,
                    ctx.dmlNs,
                    'INVALID_DRAWING',
                    ctx.path,
                );
            else if (key === second)
                props = readProps(ctx.r, child, ctx.dmlNs, 'INVALID_DRAWING', ctx.path);
            else nvPr = readAppProps(ctx, child);
        },
        { required: order },
    );
    return {
        cNvPr: ctx.required(cNvPr, '<cNvPr>'),
        props: ctx.required(props, `<${second}>`),
        nvPr: ctx.required(nvPr, '<nvPr>'),
    };
}
