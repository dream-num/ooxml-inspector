import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { parseContentTypes } from '../src/content-types.js';
import { OpcError } from '../src/errors.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

describe('parseContentTypes', () => {
    it('preserves raw Default/Override attributes and order while resolving Override over Default', () => {
        const xml = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="${CT_NS}">
    <Default Extension="RELS" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Default Extension="png" ContentType="image/png"/>
    <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>`;

        const bytes = strToU8(xml);
        const ct = parseContentTypes(bytes);
        // 即使调用方在首次 xmlDocument() 前改写外部缓冲区，延迟解析仍保持只读一致性
        bytes.fill(0);

        expect(ct.path).toBe('/[Content_Types].xml');
        expect(ct.defaults).toEqual([
            {
                extension: 'RELS',
                contentType: 'application/vnd.openxmlformats-package.relationships+xml',
            },
            { extension: 'xml', contentType: 'application/xml' },
            { extension: 'png', contentType: 'image/png' },
        ]);
        expect(ct.overrides).toEqual([
            {
                partName: '/xl/workbook.xml',
                contentType:
                    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
            },
        ]);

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

        const raw = ct.xmlDocument();
        expect(raw.root.name).toBe('Types');
        expect(ct.xmlDocument()).toBe(raw);
    });

    it('rejects wrong namespace, malformed XML, missing attrs, duplicates, and nested elements', () => {
        const invalidCases = [
            '<Types xmlns="urn:wrong"/>',
            '<Types><broken>',
            `<Types xmlns="${CT_NS}"><Default Extension="xml"/></Types>`,
            `<Types xmlns="${CT_NS}"><Override PartName="../bad.xml" ContentType="text/plain"/></Types>`,
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="a"/><Default Extension="XML" ContentType="b"/></Types>`,
            `<Types xmlns="${CT_NS}"><Override PartName="/xl/a.xml" ContentType="a"/><Override PartName="/XL/A.XML" ContentType="b"/></Types>`,
            `<Types xmlns="${CT_NS}"><Unknown/></Types>`,
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"><Nested/></Default></Types>`,
            `<Types xmlns="${CT_NS}"><Override PartName="/xl/a.xml" ContentType="application/xml"><Nested/></Override></Types>`,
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
