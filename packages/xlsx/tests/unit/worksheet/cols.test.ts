import { XmlDocument } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseCols } from '../../../src/features/worksheet/cols.js';

describe('features/worksheet/cols', () => {
    it('parses <cols>/<col> ranges with width, styleIndex, visibility, bestFit, and outline flags', () => {
        const xml = `<cols xmlns="${SPREADSHEET_NS}">
    <col min="1" max="1" width="25.5" customWidth="1"/>
    <col min="2" max="3" width="18" customWidth="1" bestFit="1"/>
    <col min="4" max="4" width="0" hidden="1" customWidth="1"/>
    <col min="5" max="6" width="10.8" outlineLevel="1" collapsed="1" phonetic="1"/>
    <col min="7" max="7" style="2"/>
</cols>`;

        const cols = parseCols(XmlDocument.parse(xml).root, '/xl/worksheets/sheet1.xml');
        expect(cols).toHaveLength(5);
        expect(cols[0]).toMatchObject({
            min: 1,
            max: 1,
            width: 25.5,
            styleIndex: undefined,
            customWidth: true,
            hidden: false,
            bestFit: false,
            outlineLevel: 0,
            collapsed: false,
            phonetic: false,
        });
        expect(cols[0]?.rawXml.name).toBe('col');
        expect(cols[1]).toMatchObject({ min: 2, max: 3, width: 18, bestFit: true });
        expect(cols[2]).toMatchObject({ min: 4, max: 4, width: 0, hidden: true });
        expect(cols[3]).toMatchObject({
            min: 5,
            max: 6,
            outlineLevel: 1,
            collapsed: true,
            phonetic: true,
        });
        expect(cols[4]).toMatchObject({
            min: 7,
            max: 7,
            width: undefined,
            styleIndex: 2,
            customWidth: false,
        });

        const strict = parseCols(
            XmlDocument.parse(
                `<x:cols xmlns:x="${SPREADSHEET_STRICT_NS}"><x:col min="1" max="2" width="12"/></x:cols>`,
            ).root,
            '/xl/worksheets/sheet1.xml',
        );
        expect(strict[0]).toMatchObject({ min: 1, max: 2, width: 12, customWidth: false });
    });

    it('throws INVALID_WORKSHEET on invalid min/max range or malformed column attributes', () => {
        for (const xml of [
            `<cols xmlns="${SPREADSHEET_NS}"><col min="0" max="1"/></cols>`,
            `<cols xmlns="${SPREADSHEET_NS}"><col min="3" max="2"/></cols>`,
            `<cols xmlns="${SPREADSHEET_NS}"><col min="1" max="1" width="-5"/></cols>`,
            `<cols xmlns="${SPREADSHEET_NS}"><col min="1" max="1" hidden="maybe"/></cols>`,
        ]) {
            try {
                parseCols(XmlDocument.parse(xml).root, '/xl/worksheets/sheet1.xml');
                expect.unreachable('expected INVALID_WORKSHEET');
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_WORKSHEET');
            }
        }
    });
});
