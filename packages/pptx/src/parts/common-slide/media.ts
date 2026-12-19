import type { XmlStartTag } from '@ooxml-inspector/xml';
import { OFFICE_REL_NS, PRESENTATION_NS } from '../../common/namespace.js';
import { readExtLst } from '../shared/ext-lst.js';
import { P14_NS, timeOffset } from '../shared/p14.js';
import type { SlideContext } from './context.js';
import type { MediaBookmark, MediaExtension, NonVisualAppExtension } from './types.js';

const mediaUri = '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}';

function empty(ctx: SlideContext, tag: XmlStartTag) {
    ctx.r.readChildren((child) => {
        if (child.namespace === P14_NS)
            ctx.fail(`Unexpected <p14:${child.name}> in <p14:${tag.name}>`);
    });
}

function bookmarks(ctx: SlideContext) {
    const list: MediaBookmark[] = [];
    ctx.r.readChildren((tag) => {
        if (tag.namespace !== P14_NS) return;
        if (tag.name !== 'bmk') ctx.fail(`Unexpected <p14:${tag.name}> in <p14:bmkLst>`);
        list.push({
            name: tag.attr('name'),
            time: timeOffset(ctx, tag.attr('time'), 'p14:bmk/@time'),
        });
        empty(ctx, tag);
    });
    return list;
}

function readMedia(ctx: SlideContext, tag: XmlStartTag, uri: string): MediaExtension {
    const embed = tag.attr('embed', OFFICE_REL_NS);
    const link = tag.attr('link', OFFICE_REL_NS);
    let trim: MediaExtension['trim'];
    let fade: MediaExtension['fade'];
    let bmkLst: MediaExtension['bmkLst'];
    let extLst: MediaExtension['extLst'] = [];
    const order = ['trim', 'fade', 'bmkLst', 'extLst'];
    let last = -1;
    ctx.r.readChildren((child) => {
        if (child.namespace !== P14_NS) return;
        const stage = order.indexOf(child.name);
        if (stage <= last)
            ctx.fail(`Unexpected, duplicate or out-of-order <p14:${child.name}> in <p14:media>`);
        last = stage;
        const offset = (name: string) =>
            timeOffset(ctx, child.attr(name), `p14:${child.name}/@${name}`);
        switch (child.name) {
            case 'trim':
                trim = { st: offset('st'), end: offset('end') };
                empty(ctx, child);
                break;
            case 'fade':
                fade = { in: offset('in'), out: offset('out') };
                empty(ctx, child);
                break;
            case 'bmkLst':
                bmkLst = bookmarks(ctx);
                break;
            case 'extLst':
                extLst = readExtLst(ctx.r, PRESENTATION_NS, ctx.code, ctx.path);
                break;
        }
    });
    return { type: 'media', uri, embed, link, trim, fade, bmkLst, extLst };
}

/** 只在 p:nvPr 下识别 MS-PPTX §2.2.4 的媒体扩展。 */
export function readAppExtensions(ctx: SlideContext): readonly NonVisualAppExtension[] {
    return readExtLst(ctx.r, ctx.pmlNs, ctx.code, ctx.path, (r, _tag, uri) => {
        if (uri !== mediaUri) return;
        let media: MediaExtension | undefined;
        r.readChildren((child) => {
            if (media || child.namespace !== P14_NS || child.name !== 'media')
                ctx.fail('Expected a single <p14:media> in media extension');
            media = readMedia(ctx, child, uri);
        });
        return ctx.required(media, '<p14:media>');
    });
}
