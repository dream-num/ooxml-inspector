import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { isPresentationNs } from '../../common/namespace.js';
import { type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import { PptxError } from '../../errors.js';
import { SlideContext } from '../common-slide/context.js';

/** 用户定义标签（ECMA-376 Part 1 §19.3.3.1）。 @public */
export interface UserDefinedTag {
    readonly name: string;
    readonly val: string;
}

/** 用户定义标签部件（§13.3.12）。保留声明顺序和同名项。 @public */
export interface TagsPart extends XmlPartModel {
    readonly tags: readonly UserDefinedTag[];
}

export function parseTagsPart(part: Part): TagsPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isPresentationNs(root.namespace) || root.name !== 'tagLst')
            throw new PptxError('INVALID_TAGS', `Expected p:tagLst in ${path}`, { path });
        const ctx = new SlideContext(r, root.namespace, 'INVALID_TAGS', path);
        const tags: UserDefinedTag[] = [];
        r.readChildren((tag) => {
            if (tag.namespace === ctx.dmlNs) ctx.fail(`Unexpected <a:${tag.name}> in tagLst`);
            if (tag.namespace !== ctx.pmlNs) return;
            if (tag.name !== 'tag') ctx.fail('Expected tag in tagLst');
            const name = ctx.required(tag.attr('name'), 'tag/@name');
            const val = ctx.required(tag.attr('val'), 'tag/@val');
            ctx.sequence(tag, [], () => {});
            tags.push({ name, val });
        });
        return { ...createXmlPartBase(part, bytes, ctx.diagnostics()), tags };
    });
}
