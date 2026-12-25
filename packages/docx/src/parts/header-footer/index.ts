import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { createXmlPartBase } from '../../common/part-base.js';
import { readBlockContainer } from '../shared/block.js';
import { readWordRoot } from '../shared/reader.js';
import type { FooterPart, HeaderPart } from './model.js';

function parseHeaderFooter(part: Part, name: 'hdr' | 'ftr') {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const code = name === 'hdr' ? 'INVALID_HEADER' : 'INVALID_FOOTER';
        const { host } = readWordRoot(r, part.path, name, code);
        const { blocks } = readBlockContainer(r, host, name);
        return { ...createXmlPartBase(part, bytes, host.ctx), blocks };
    });
}

export function parseHeaderPart(part: Part): HeaderPart {
    return parseHeaderFooter(part, 'hdr');
}

export function parseFooterPart(part: Part): FooterPart {
    return parseHeaderFooter(part, 'ftr');
}
