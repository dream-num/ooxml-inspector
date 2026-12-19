import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { P188_NS, PRESENTATION_NS } from '../../common/namespace.js';
import { PartParseContext, type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import { PptxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { readGuid } from '../shared/guid.js';

/** 现代批注的作者声明（MS-PPTX §2.16.3.1）。 @public */
export interface PresentationAuthor {
    readonly id: string;
    readonly name: string;
    readonly initials: string | undefined;
    readonly userId: string;
    readonly providerId: string;
    readonly extLst: readonly UnknownExtension[] | undefined;
}

/** 演示文稿的现代批注作者列表，不合并传统批注作者。 @public */
export interface AuthorsPart extends XmlPartModel {
    readonly authors: readonly PresentationAuthor[];
}

export function parseAuthorsPart(part: Part): AuthorsPart {
    const path = part.path;
    const bytes = part.bytes();
    const ctx = new PartParseContext(path);
    function fail(reason: string): never {
        throw new PptxError('INVALID_AUTHORS', `${reason} in ${path}`, { path });
    }
    const authors: PresentationAuthor[] = [];
    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.namespace !== P188_NS || root.name !== 'authorLst')
            fail('Expected p188:authorLst');
        r.readChildren((tag) => {
            if (tag.namespace !== P188_NS) return;
            if (tag.name !== 'author') fail(`Unexpected <${tag.name}> in authorLst`);
            const id = readGuid(ctx, tag, fail);
            const name = tag.attr('name') ?? fail('Missing author/@name');
            const initials = tag.attr('initials');
            const userId = tag.attr('userId') ?? fail('Missing author/@userId');
            const providerId = tag.attr('providerId') ?? fail('Missing author/@providerId');
            let extLst: readonly UnknownExtension[] | undefined;
            r.readChildren((child) => {
                if (child.namespace !== P188_NS) return;
                if (child.name !== 'extLst' || extLst !== undefined)
                    fail(`Unexpected <${child.name}> in author`);
                if (child.attr('mod') !== undefined) fail('Unexpected mod on author/extLst');
                extLst = readExtLst(r, PRESENTATION_NS, 'INVALID_AUTHORS', path);
            });
            authors.push({ id, name, initials, userId, providerId, extLst });
        });
    });
    return { ...createXmlPartBase(part, bytes, ctx.diagnostics()), authors };
}
