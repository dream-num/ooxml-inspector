import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { isPresentationNs } from '../../common/namespace.js';
import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { PptxError } from '../../errors.js';
import { SlideContext } from '../common-slide/context.js';

const errorCodes = {
    sldLayout: 'INVALID_SLIDE_LAYOUT',
    sldMaster: 'INVALID_SLIDE_MASTER',
    handoutMaster: 'INVALID_HANDOUT_MASTER',
    notesMaster: 'INVALID_NOTES_MASTER',
    notes: 'INVALID_NOTES_SLIDE',
} as const;

/** 版式、母版与备注页共用根节点校验与按需 XML 快照。 */
export function readSlideRoot<T>(
    part: Part,
    name: keyof typeof errorCodes,
    read: (ctx: SlideContext, root: XmlStartTag) => T,
): XmlPartModel & T {
    const path = part.path;
    const bytes = part.bytes();
    const code = errorCodes[name];
    const data = readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.name !== name || !isPresentationNs(root.namespace)) {
            throw new PptxError(code, `Expected PresentationML <${name}> in ${path}`, { path });
        }
        return read(new SlideContext(r, root.namespace, code, path), root);
    });
    return {
        path,
        rawPart: part,
        diagnostics: EMPTY_DIAGNOSTICS,
        xmlDocument: createLazyXmlDocument(bytes),
        ...data,
    };
}
