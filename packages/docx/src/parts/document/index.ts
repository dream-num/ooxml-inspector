import { PartParseContext } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    WORD_NS,
    WORD_STRICT_NS,
} from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseHexColor } from '../../common/xml-attr.js';
import { DocxError } from '../../errors.js';
import { readTheme } from '../shared/color.js';
import { readParagraph } from '../shared/paragraph.js';
import { RUN_LEVEL_ELEMENTS, type WordHost, invalid, isMath, optional } from '../shared/reader.js';
import type { BodyBlock, DocumentBackground, DocumentBody, DocumentPart } from './model.js';

const SKIPPED_BLOCKS = new Set(['customXml', 'sdt', 'tbl', 'altChunk']);

function readBackground(r: XmlReader, tag: XmlStartTag, host: WordHost): DocumentBackground {
    const background = {
        color: optional(host, tag, 'color', parseHexColor),
        ...readTheme(host, tag),
    };
    let hasDrawing = false;
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'drawing' || hasDrawing) {
            invalid(host, `Unexpected or duplicate <w:${child.name}> in <w:background>`);
        }
        hasDrawing = true;
    });
    return background;
}

function readBody(r: XmlReader, host: WordHost): DocumentBody {
    const blocks: BodyBlock[] = [];
    let hasSectPr = false;
    r.readChildren((child) => {
        if (isMath(host, child)) {
            if (hasSectPr) invalid(host, `Unexpected <m:${child.name}> after final <w:sectPr>`);
            return;
        }
        if (child.namespace !== host.ns) return;
        if (hasSectPr) invalid(host, `Unexpected <w:${child.name}> after final <w:sectPr>`);
        if (child.name === 'sectPr') {
            hasSectPr = true;
        } else if (child.name === 'p') {
            blocks.push({ type: 'paragraph', paragraph: readParagraph(r, host) });
        } else if (!SKIPPED_BLOCKS.has(child.name) && !RUN_LEVEL_ELEMENTS.has(child.name)) {
            invalid(host, `Unexpected <w:${child.name}> in <w:body>`);
        }
    });
    return { blocks };
}

/** 按 CT_Document 的声明顺序读取主文档，未建模子树由游标跳过。 */
export function parseDocumentPart(part: Part): DocumentPart {
    const bytes = part.bytes();
    const ctx = new PartParseContext(part.path);
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ns = root.namespace;
        if (root.name !== 'document' || (ns !== WORD_NS && ns !== WORD_STRICT_NS)) {
            throw new DocxError(
                'INVALID_DOCUMENT',
                `Expected WordprocessingML <document>, got <${root.name}> (${ns ?? 'no namespace'}) in ${part.path}`,
                { path: part.path },
            );
        }
        const isStrict = ns === WORD_STRICT_NS;
        const host: WordHost = {
            ns,
            relNs: isStrict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS,
            isStrict,
            errorCode: 'INVALID_DOCUMENT',
            partPath: part.path,
            ctx,
        };
        const conformance = root.attr('conformance', ns);
        if (
            conformance !== undefined &&
            conformance !== 'strict' &&
            conformance !== 'transitional'
        ) {
            invalid(host, `Invalid w:conformance ${JSON.stringify(conformance)}`);
        }

        let background: DocumentBackground | undefined;
        let body: DocumentBody | undefined;
        r.readChildren((child) => {
            if (child.namespace !== ns) return;
            if (child.name === 'background' && background === undefined && body === undefined) {
                background = readBackground(r, child, host);
            } else if (child.name === 'body' && body === undefined) {
                body = readBody(r, host);
            } else {
                invalid(
                    host,
                    `Unexpected, duplicate or out-of-order <w:${child.name}> in <w:document>`,
                );
            }
        });
        return { ...createXmlPartBase(part, bytes, ctx), conformance, background, body };
    });
}
