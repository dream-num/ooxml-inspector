import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseHexColor } from '../../common/xml-attr.js';
import { readBlockContainer } from '../shared/block.js';
import { readTheme } from '../shared/color.js';
import { type WordHost, invalid, optional, readWordRoot } from '../shared/reader.js';
import type { DocumentBackground, DocumentBody, DocumentPart } from './model.js';

function readBackground(r: XmlReader, tag: XmlStartTag, host: WordHost): DocumentBackground {
    const background = {
        color: optional(host, tag, 'color', parseHexColor),
        ...readTheme(host, tag),
    };
    let hasDrawing = false;
    r.readChildren((child) => {
        if (child.namespace !== host.ns) return;
        if (child.name !== 'drawing' || hasDrawing) {
            invalid(host, `Unexpected or duplicate <w:${child.name}> in <w:background>`);
        }
        hasDrawing = true;
    });
    return background;
}

/** 按 CT_Document 的声明顺序读取主文档，未建模子树由游标跳过。 */
export function parseDocumentPart(part: Part): { document: DocumentPart; relNs: string } {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { root, host } = readWordRoot(r, part.path, 'document', 'INVALID_DOCUMENT');
        const { ns, ctx, relNs } = host;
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
                body = readBlockContainer(r, host, 'body');
            } else {
                invalid(
                    host,
                    `Unexpected, duplicate or out-of-order <w:${child.name}> in <w:document>`,
                );
            }
        });
        return {
            document: { ...createXmlPartBase(part, bytes, ctx), conformance, background, body },
            relNs,
        };
    });
}
