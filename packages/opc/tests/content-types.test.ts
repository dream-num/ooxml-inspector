import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { parseContentTypes } from '../src/content-types.js';
import { OpcError } from '../src/errors.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

describe('parseContentTypes', () => {
    it('parses Default and Override entries and prefers Override over Default', () => {
        const xml = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="${CT_NS}">
    <Default Extension="RELS" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Default Extension="png" ContentType="image/png"/>
    <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>`;

        const ct = parseContentTypes(strToU8(xml));

        expect(ct.defaults.get('rels')).toBe(
            'application/vnd.openxmlformats-package.relationships+xml',
        );
        expect(ct.overrides.get('/xl/workbook.xml')).toBe(
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
        );

        // Override 优先于 Default，且支持带/不带前导 '/' 与 ASCII 大小写不敏感查找
        expect(ct.resolve('xl/Workbook.XML')).toBe(
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
        );
        expect(ct.resolve('/xl/worksheets/sheet1.xml')).toBe('application/xml');
        expect(ct.resolve('/_rels/.rels')).toBe(
            'application/vnd.openxmlformats-package.relationships+xml',
        );
        expect(ct.resolve('/xl/media/IMAGE1.PNG')).toBe('image/png');
        expect(ct.resolve('/xl/embeddings/unknown.bin')).toBeUndefined();
        expect(ct.rawXml.root.name).toBe('Types');
    });

    it('rejects wrong namespace, malformed XML, missing attrs, and duplicates', () => {
        const invalidCases = [
            '<Types xmlns="urn:wrong"/>',
            '<Types><broken>',
            `<Types xmlns="${CT_NS}"><Default Extension="xml"/></Types>`,
            `<Types xmlns="${CT_NS}"><Override PartName="../bad.xml" ContentType="text/plain"/></Types>`,
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="a"/><Default Extension="XML" ContentType="b"/></Types>`,
            `<Types xmlns="${CT_NS}"><Override PartName="/xl/a.xml" ContentType="a"/><Override PartName="/XL/A.XML" ContentType="b"/></Types>`,
            `<Types xmlns="${CT_NS}"><Unknown/></Types>`,
        ];

        for (const xml of invalidCases) {
            try {
                parseContentTypes(strToU8(xml));
                expect.unreachable(`expected failure for: ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(OpcError);
                expect((err as OpcError).code).toBe('INVALID_CONTENT_TYPES');
            }
        }
    });
});
