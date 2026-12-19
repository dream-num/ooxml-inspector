import {
    DrawingMlError,
    readDrawingPoint2D,
    readDrawingTextBody,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { P188_NS, PRESENTATION_NS } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { parsePercentage, trimXmlWs } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import { SlideContext } from '../common-slide/context.js';
import { parseDateTime } from '../shared/date-time.js';
import { readExtLst } from '../shared/ext-lst.js';
import { parseGuid } from '../shared/guid.js';
import { readAnchor } from './anchors.js';
import type {
    ModernComment,
    ModernCommentAnchor,
    ModernCommentReply,
    ModernCommentsPart,
} from './types.js';

function attributes(ctx: SlideContext, tag: XmlStartTag) {
    const guid = (name: string) =>
        parseGuid(ctx.required(tag.attr(name), name)) ?? ctx.fail(`Invalid ${tag.name}/@${name}`);
    return {
        id: guid('id'),
        authorId: guid('authorId'),
        status: ctx.enumAttr(tag, 'status', ['active', 'resolved', 'closed']),
        created:
            parseDateTime(ctx.required(tag.attr('created'), 'created')) ??
            ctx.fail('Invalid created'),
    };
}
function readReplies(ctx: SlideContext) {
    const replies: ModernCommentReply[] = [];
    ctx.r.readChildren((tag) => {
        if (tag.namespace !== P188_NS) return;
        if (tag.name !== 'reply') ctx.fail('Expected reply in replyLst');
        const attrs = attributes(ctx, tag);
        let txBody: ModernCommentReply['txBody'];
        let extLst: ModernCommentReply['extLst'];
        ctx.sequence(
            tag,
            ['txBody', 'extLst'],
            (child) => {
                if (child.name === 'txBody')
                    txBody = readDrawingTextBody(ctx.r, ctx.dmlNs, 'INVALID_DRAWING', ctx.path);
                else extLst = extensions(ctx, child);
            },
            {
                pmlOnly: true,
                readForeign: (child) => {
                    if (readAnchor(ctx, child)) ctx.fail('Unexpected anchor in reply');
                    return undefined;
                },
            },
        );
        replies.push({ ...attrs, txBody, extLst });
    });
    return replies;
}
function extensions(ctx: SlideContext, tag: XmlStartTag) {
    if (tag.attr('mod') !== undefined) ctx.fail('Unexpected mod on comment extLst');
    return readExtLst(ctx.r, PRESENTATION_NS, ctx.code, ctx.path);
}
function readComment(ctx: SlideContext, tag: XmlStartTag): ModernComment {
    const attrs = attributes(ctx, tag);
    function date(name: string) {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : (parseDateTime(raw) ?? ctx.fail(`Invalid cm/@${name}`));
    }
    const startDate = date('startDate');
    const dueDate = date('dueDate');
    const title = tag.attr('title');
    const assigned = tag.attr('assignedTo');
    const assignedTo =
        assigned === undefined
            ? undefined
            : (assigned.match(/[^ \t\r\n]+/g) ?? []).map(
                  (raw) => parseGuid(raw) ?? ctx.fail('Invalid assignedTo'),
              );
    const raw = tag.attr('complete');
    let complete: number | undefined;
    if (raw !== undefined) {
        const value = trimXmlWs(raw);
        if (!/^(?:100|[0-9]{1,2})(?:\.[0-9]{1,2})?%$/.test(value)) ctx.fail('Invalid complete');
        complete = parsePercentage(value, true);
    }
    const anchors: ModernCommentAnchor[] = [];
    let pos: ModernComment['pos'];
    let replyLst: ModernComment['replyLst'];
    let txBody: ModernComment['txBody'];
    let extLst: ModernComment['extLst'];
    ctx.r.readChildren((child) => {
        const anchor = readAnchor(ctx, child);
        if (anchor) {
            const previous = anchors[0]?.type;
            if (
                pos ||
                replyLst ||
                txBody ||
                extLst ||
                (previous &&
                    (previous !== anchor.type ||
                        previous === 'unknownAnchor' ||
                        previous === 'sldMkLst'))
            )
                ctx.fail('Unexpected comment anchor');
            anchors.push(anchor);
            return;
        }
        if (child.namespace !== P188_NS) return;
        if (child.name === 'pos' && !pos && !replyLst && !txBody && !extLst) {
            pos = readDrawingPoint2D(child, 'cm/pos', 'INVALID_DRAWING', ctx.path);
            ctx.sequence(child, [], () => {});
        } else if (child.name === 'replyLst' && !replyLst && !txBody && !extLst)
            replyLst = readReplies(ctx);
        else if (child.name === 'txBody' && !txBody && !extLst)
            txBody = readDrawingTextBody(ctx.r, ctx.dmlNs, 'INVALID_DRAWING', ctx.path);
        else if (child.name === 'extLst' && !extLst) extLst = extensions(ctx, child);
        else ctx.fail(`Unexpected <${child.name}> in cm`);
    });
    return {
        ...attrs,
        startDate,
        dueDate,
        title,
        assignedTo,
        complete,
        anchors,
        pos,
        replyLst,
        txBody,
        extLst,
    };
}

export function parseModernCommentsPart(part: Part): ModernCommentsPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ctx = new SlideContext(r, P188_NS, 'INVALID_MODERN_COMMENTS', path);
        if (root.namespace !== P188_NS || root.name !== 'cmLst') ctx.fail('Expected p188:cmLst');
        const comments: ModernComment[] = [];
        try {
            r.readChildren((tag) => {
                if (tag.namespace !== P188_NS) return;
                if (tag.name !== 'cm') ctx.fail('Expected cm in cmLst');
                comments.push(readComment(ctx, tag));
            });
        } catch (error) {
            if (error instanceof DrawingMlError)
                throw new PptxError(ctx.code, error.message, { path, cause: error });
            throw error;
        }
        return { ...createXmlPartBase(part, bytes, ctx.diagnostics()), comments };
    });
}
