import type { XmlStartTag } from '@ooxml-inspector/xml';
import { P188_NS } from '../../common/namespace.js';
import { parseSignedInt, parseUnsignedInt } from '../../common/xml-attr.js';
import type { SlideContext } from '../common-slide/context.js';
import { parseGuid } from '../shared/guid.js';
import type { CommentMoniker, ModernCommentAnchor } from './types.js';

const PC = 'http://schemas.microsoft.com/office/powerpoint/2013/main/command';
const AC = 'http://schemas.microsoft.com/office/drawing/2013/main/command';

function readMoniker(ctx: SlideContext, tag: XmlStartTag): CommentMoniker | undefined {
    const type = tag.name;
    function numberAttr(t: XmlStartTag, name: string, signed = false) {
        const raw = t.attr(name);
        if (raw === undefined) return undefined;
        return (
            (signed ? parseSignedInt(raw) : parseUnsignedInt(raw)) ??
            ctx.fail(`Invalid ${t.name}/@${name}`)
        );
    }
    if (tag.namespace === PC) {
        if (type === 'docMk') return { type };
        if (type === 'sldMk' || type === 'sldMasterMk' || type === 'sldLayoutMk') {
            const sldId = ctx.required(numberAttr(tag, 'sldId'), 'sldId');
            if (type === 'sldMk' ? sldId < 256 || sldId >= 2147483648 : sldId < 2147483648)
                ctx.fail(`Invalid ${type}/@sldId`);
            return { type, sldId, cId: numberAttr(tag, 'cId') };
        }
    }
    if (tag.namespace !== AC) return undefined;
    switch (type) {
        case 'txMk': {
            let context: Extract<CommentMoniker, { type: 'txMk' }>['context'];
            const cp = ctx.required(numberAttr(tag, 'cp', true), 'cp');
            const len = numberAttr(tag, 'len', true);
            ctx.r.readChildren((child) => {
                if (child.namespace !== AC) return;
                if (child.name !== 'context' || context) ctx.fail('Unexpected child in txMk');
                context = {
                    len: numberAttr(child, 'len'),
                    hash: ctx.required(numberAttr(child, 'hash'), 'hash'),
                };
            });
            return { type, cp, len, context };
        }
        case 'spMk':
        case 'grpSpMk':
        case 'graphicFrameMk':
        case 'cxnSpMk':
        case 'picMk':
        case 'inkMk': {
            const creationId = tag.attr('creationId');
            return {
                type,
                id: ctx.required(numberAttr(tag, 'id'), 'id'),
                creationId:
                    creationId === undefined
                        ? undefined
                        : (parseGuid(creationId) ?? ctx.fail('Invalid creationId')),
            };
        }
    }
    return undefined;
}

export function readAnchor(ctx: SlideContext, tag: XmlStartTag): ModernCommentAnchor | undefined {
    const type = tag.name;
    if (tag.namespace === P188_NS && type === 'unknownAnchor') {
        ctx.sequence(tag, [], () => {});
        return { type };
    }
    if (
        !(
            (tag.namespace === PC && type === 'sldMkLst') ||
            (tag.namespace === AC && (type === 'deMkLst' || type === 'txMkLst'))
        )
    )
        return undefined;
    const monikers: CommentMoniker[] = [];
    ctx.r.readChildren((child) => {
        const item = readMoniker(ctx, child);
        if (item) monikers.push(item);
    });
    return { type, monikers };
}
