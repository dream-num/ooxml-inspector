import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { PRESENTATION_STRICT_NS, isPresentationNs } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { PptxError } from '../../errors.js';
import { SlideContext } from '../common-slide/context.js';

const errorCodes = {
    viewPr: 'INVALID_VIEW_PROPERTIES',
    presentationPr: 'INVALID_PRESENTATION_PROPERTIES',
    sldLayout: 'INVALID_SLIDE_LAYOUT',
    sldMaster: 'INVALID_SLIDE_MASTER',
    handoutMaster: 'INVALID_HANDOUT_MASTER',
    notesMaster: 'INVALID_NOTES_MASTER',
    notes: 'INVALID_NOTES_SLIDE',
} as const;

/** 演示文稿属性、视图属性、版式、母版与备注页共用根节点校验与按需 XML 快照。 */
export function readSlideRoot<T>(
    part: Part,
    name: keyof typeof errorCodes,
    read: (ctx: SlideContext, root: XmlStartTag) => T,
): XmlPartModel & T {
    return readSlideRootWithVariant(part, name, read).model;
}

/** 流式解析时一并返回宿主变体，供画布门面选择兼容分支。 */
export function readSlideRootWithVariant<T>(
    part: Part,
    name: keyof typeof errorCodes,
    read: (ctx: SlideContext, root: XmlStartTag) => T,
): { model: XmlPartModel & T; strict: boolean } {
    const path = part.path;
    const bytes = part.bytes();
    const code = errorCodes[name];
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.name !== name || !isPresentationNs(root.namespace)) {
            throw new PptxError(code, `Expected PresentationML <${name}> in ${path}`, { path });
        }
        const ctx = new SlideContext(r, root.namespace, code, path);
        const data = read(ctx, root);
        return {
            model: { ...createXmlPartBase(part, bytes, ctx.diagnostics()), ...data },
            strict: root.namespace === PRESENTATION_STRICT_NS,
        };
    });
}
