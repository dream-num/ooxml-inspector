import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { readExtLst } from '../shared/ext-lst.js';
import { P14_NS } from '../shared/p14.js';
import type { SlideContext } from './context.js';
import { readMediaExtension } from './media.js';
import type { CommonSlideDataExtension, NonVisualAppExtension } from './types.js';

function singleChild<T>(ctx: SlideContext, name: string, read: (child: XmlStartTag) => T): T {
    let value: T | undefined;
    ctx.r.readChildren((child) => {
        if (value !== undefined || child.namespace !== P14_NS || child.name !== name)
            ctx.fail(`Expected a single <p14:${name}> in ${name} extension`);
        value = read(child);
    });
    return ctx.required(value, `<p14:${name}>`);
}

function randomId<T extends 'creationId' | 'modId'>(ctx: SlideContext, uri: string, type: T) {
    return singleChild(ctx, type, (tag) => {
        const field = `p14:${type}/@val`;
        const val =
            parseUnsignedInt(ctx.required(tag.attr('val'), field)) ?? ctx.fail(`Invalid ${field}`);
        ctx.r.readChildren((child) => {
            if (child.namespace === P14_NS)
                ctx.fail(`Unexpected <p14:${child.name}> in <p14:${type}>`);
        });
        return { type, uri, val };
    });
}

/** MS-PPTX §2.2.9 按扩展的宿主和 URI 区分两种 CT_RandomId。 */
export function readCanvasExtensions(ctx: SlideContext): readonly CommonSlideDataExtension[] {
    return readExtLst(ctx.r, ctx.pmlNs, ctx.code, ctx.path, (_r, _tag, uri) => {
        if (uri === '{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}')
            return randomId(ctx, uri, 'creationId');
    });
}

export function readAppExtensions(ctx: SlideContext): readonly NonVisualAppExtension[] {
    return readExtLst(ctx.r, ctx.pmlNs, ctx.code, ctx.path, (_r, _tag, uri) => {
        if (uri === '{D42A27DB-BD31-4B8C-83A1-F6EECF244321}') return randomId(ctx, uri, 'modId');
        if (uri === '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}')
            return singleChild(ctx, 'media', (child) => readMediaExtension(ctx, child, uri));
    });
}
