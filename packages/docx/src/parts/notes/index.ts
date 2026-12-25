import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseDecimalId } from '../../common/xml-attr.js';
import { readBlockContainer } from '../shared/block.js';
import { oneOf, optional, readSequence, readWordRoot, required } from '../shared/reader.js';
import type { EndnotesPart, FootnotesPart, Note, NoteType } from './model.js';

const parseNoteType = oneOf<NoteType>([
    'normal',
    'separator',
    'continuationSeparator',
    'continuationNotice',
]);

function parseNotes(part: Part, item: 'footnote' | 'endnote') {
    const bytes = part.bytes();
    const root = `${item}s`;
    const code = item === 'footnote' ? 'INVALID_FOOTNOTES' : 'INVALID_ENDNOTES';
    return readXmlBytes(bytes, (r) => {
        const { host } = readWordRoot(r, part.path, root, code);
        const notes: Note[] = [];
        readSequence(
            r,
            host,
            root,
            [item],
            (tag) => {
                const id = required(host, tag, 'id', parseDecimalId);
                const type = optional(host, tag, 'type', parseNoteType);
                notes.push({
                    id,
                    ...(type !== undefined && { type }),
                    ...readBlockContainer(r, host, item),
                });
            },
            { complete: true, repeatable: [item] },
        );
        return { base: createXmlPartBase(part, bytes, host.ctx), notes };
    });
}

export function parseFootnotesPart(part: Part): FootnotesPart {
    const { base, notes } = parseNotes(part, 'footnote');
    return { ...base, footnotes: notes };
}

export function parseEndnotesPart(part: Part): EndnotesPart {
    const { base, notes } = parseNotes(part, 'endnote');
    return { ...base, endnotes: notes };
}
