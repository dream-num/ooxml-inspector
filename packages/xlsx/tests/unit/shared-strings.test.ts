import { XmlError } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../src/common/namespace.js';
import { XlsxError } from '../../src/errors.js';
import { parseSharedStrings } from '../../src/features/shared-strings/index.js';

const toBytes = (s: string): Uint8Array => new TextEncoder().encode(s);

describe('features/shared-strings', () => {
    it('parses plain, padded, rich-text, phonetic, and ST_Xstring items', () => {
        const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="${SPREADSHEET_NS}" count="5" uniqueCount="5">
    <si><t>Hello</t></si>
    <si><t xml:space="preserve">  padded  </t></si>
    <si><r><t>Bold</t></r><r><rPr><b/></rPr><t>Normal</t></r></si>
    <si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0"/></si>
    <si><t>a_x000D_&#10;b_x005F_x000D_</t></si>
</sst>`;

        expect(parseSharedStrings(toBytes(xml), '/xl/sharedStrings.xml')).toEqual([
            'Hello',
            '  padded  ',
            'BoldNormal',
            '東京',
            'a\r\nb_x000D_',
        ]);
    });

    it('supports Strict SpreadsheetML and empty <sst/>', () => {
        const strictXml = `<x:sst xmlns:x="${SPREADSHEET_STRICT_NS}"><x:si><x:t>Strict</x:t></x:si></x:sst>`;
        expect(parseSharedStrings(toBytes(strictXml), '/xl/sharedStrings.xml')).toEqual(['Strict']);

        const emptyXml = `<sst xmlns="${SPREADSHEET_NS}"/>`;
        expect(parseSharedStrings(toBytes(emptyXml), '/xl/sharedStrings.xml')).toEqual([]);
    });

    it('throws INVALID_SHARED_STRINGS on non-<sst> root and propagates XmlError on malformed XML', () => {
        try {
            parseSharedStrings(
                toBytes(`<other xmlns="${SPREADSHEET_NS}"/>`),
                '/xl/sharedStrings.xml',
            );
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(XlsxError);
            expect((err as XlsxError).code).toBe('INVALID_SHARED_STRINGS');
        }

        expect(() =>
            parseSharedStrings(toBytes('<sst><broken>'), '/xl/sharedStrings.xml'),
        ).toThrowError(XmlError);
    });
});
