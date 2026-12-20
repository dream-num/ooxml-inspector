import {
    DrawingMlError,
    type DrawingPoint2D,
    readDrawingPoint2D,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { isPresentationNs } from '../../common/namespace.js';
import { type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import { SlideContext } from '../common-slide/context.js';
import type { ModifiedExtensions } from '../common-slide/types.js';
import { parseDateTime } from '../shared/date-time.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** 传统批注作者（ECMA-376 Part 1 §19.4.2）。 @public */
export interface LegacyCommentAuthor {
    readonly id: number;
    readonly name: string;
    readonly initials: string;
    readonly lastIdx: number;
    readonly clrIdx: number;
    readonly extLst: readonly UnknownExtension[] | undefined;
}

/** 传统批注作者表（ECMA-376 Part 1 §13.3.1）。 @public */
export interface LegacyCommentAuthorsPart extends XmlPartModel {
    readonly authors: readonly LegacyCommentAuthor[];
}

/** 传统批注（ECMA-376 Part 1 §19.4.1），保留原文和作者编号。 @public */
export interface LegacyComment {
    readonly extLst: readonly UnknownExtension[] | undefined;
    readonly extLstMod: boolean | undefined;
    readonly authorId: number;
    readonly idx: number;
    readonly dt: string | undefined;
    readonly pos: DrawingPoint2D;
    readonly text: string;
}

/** 单页的传统批注列表（ECMA-376 Part 1 §13.3.2）。 @public */
export interface LegacyCommentsPart extends XmlPartModel {
    readonly comments: readonly LegacyComment[];
}

function uint(ctx: SlideContext, tag: XmlStartTag, name: string) {
    const raw = ctx.required(tag.attr(name), `${tag.name}/@${name}`);
    return parseUnsignedInt(raw) ?? ctx.fail(`Invalid ${tag.name}/@${name}`);
}

export function parseLegacyCommentAuthorsPart(part: Part): LegacyCommentAuthorsPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isPresentationNs(root.namespace) || root.name !== 'cmAuthorLst')
            throw new PptxError('INVALID_COMMENT_AUTHORS', `Expected p:cmAuthorLst in ${path}`, {
                path,
            });
        const ctx = new SlideContext(r, root.namespace, 'INVALID_COMMENT_AUTHORS', path);
        const authors: LegacyCommentAuthor[] = [];
        r.readChildren((tag) => {
            if (tag.namespace !== ctx.pmlNs) return;
            if (tag.name !== 'cmAuthor') ctx.fail('Expected cmAuthor in cmAuthorLst');
            const id = uint(ctx, tag, 'id');
            const name = ctx.required(tag.attr('name'), 'cmAuthor/@name');
            const initials = ctx.required(tag.attr('initials'), 'cmAuthor/@initials');
            const lastIdx = uint(ctx, tag, 'lastIdx');
            const clrIdx = uint(ctx, tag, 'clrIdx');
            let extLst: LegacyCommentAuthor['extLst'];
            ctx.sequence(
                tag,
                ['extLst'],
                (child) => {
                    if (child.attr('mod') !== undefined)
                        ctx.fail('Unexpected mod on cmAuthor extLst');
                    extLst = ctx.extensions();
                },
                { pmlOnly: true },
            );
            authors.push({ id, name, initials, lastIdx, clrIdx, extLst });
        });
        return { ...createXmlPartBase(part, bytes, ctx.diagnostics()), authors };
    });
}

function readComment(ctx: SlideContext, tag: XmlStartTag): LegacyComment {
    const authorId = uint(ctx, tag, 'authorId');
    const idx = uint(ctx, tag, 'idx');
    const raw = tag.attr('dt');
    const dt = raw === undefined ? undefined : (parseDateTime(raw) ?? ctx.fail('Invalid cm/@dt'));
    let pos: DrawingPoint2D | undefined;
    let text: string | undefined;
    let ext: ModifiedExtensions | undefined;
    ctx.sequence(
        tag,
        ['pos', 'text', 'extLst'],
        (child) => {
            switch (child.name) {
                case 'pos':
                    pos = readDrawingPoint2D(child, 'cm/pos', 'INVALID_DRAWING', ctx.path);
                    ctx.sequence(child, [], () => {});
                    return;
                case 'text':
                    text = ctx.r.readSimpleText() ?? ctx.fail('Invalid cm/text content');
                    return;
                case 'extLst':
                    ext = ctx.modifiedExtensions(child);
                    return;
            }
        },
        { pmlOnly: true, required: ['pos', 'text'] },
    );
    return {
        authorId,
        idx,
        dt,
        pos: ctx.required(pos, 'cm/pos'),
        text: ctx.required(text, 'cm/text'),
        extLst: ext?.extLst,
        extLstMod: ext?.extLstMod,
    };
}

export function parseLegacyCommentsPart(part: Part): LegacyCommentsPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isPresentationNs(root.namespace) || root.name !== 'cmLst')
            throw new PptxError('INVALID_COMMENTS', `Expected p:cmLst in ${path}`, { path });
        const ctx = new SlideContext(r, root.namespace, 'INVALID_COMMENTS', path);
        const comments: LegacyComment[] = [];
        try {
            r.readChildren((tag) => {
                if (tag.namespace !== ctx.pmlNs) return;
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
