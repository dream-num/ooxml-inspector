import { XmlDocument } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseWorksheet } from '../../../src/features/worksheet/index.js';

describe('features/worksheet (dispatcher)', () => {
    it('dispatches worksheet children in a single pass, merges multiple <cols> blocks, and ignores foreign namespaces', () => {
        const xml = `<x:worksheet xmlns:x="${SPREADSHEET_STRICT_NS}" xmlns:ext="urn:example:ext">
    <ext:dimension ref="INVALID_IGNORED"/>
    <x:dimension ref="A1:B2"/>
    <x:sheetFormatPr baseColWidth="10" defaultRowHeight="16"/>
    <x:cols><x:col min="1" max="1" width="20" customWidth="1"/></x:cols>
    <x:cols><x:col min="2" max="3" width="30"/></x:cols>
    <x:sheetData><x:row r="1" ht="24" customHeight="1"><x:c r="A1"><x:v>7</x:v></x:c></x:row></x:sheetData>
    <x:mergeCells count="1"><x:mergeCell ref="A1:B1"/></x:mergeCells>
</x:worksheet>`;

        const parsed = parseWorksheet(XmlDocument.parse(xml), [], '/xl/worksheets/sheet1.xml');
        expect(parsed.dimension?.ref).toBe('A1:B2');
        expect(parsed.sheetFormatPr).toMatchObject({ baseColWidth: 10, defaultRowHeight: 16 });
        expect(parsed.cols.map((c) => [c.min, c.max, c.width, c.customWidth])).toEqual([
            [1, 1, 20, true],
            [2, 3, 30, false],
        ]);
        expect(parsed.rows.size).toBe(1);
        expect(parsed.rows.get(1)).toMatchObject({
            row: 1,
            height: 24,
            customHeight: true,
        });
        expect(parsed.mergeCells.map((m) => m.ref)).toEqual(['A1:B1']);
        expect(parsed.rows.get(1)?.cells.get(1)?.value).toBe(7);
    });

    it('returns empty defaults when optional children are omitted and rejects non-worksheet roots', () => {
        const empty = parseWorksheet(
            XmlDocument.parse(`<worksheet xmlns="${SPREADSHEET_NS}"/>`),
            [],
            '/xl/worksheets/empty.xml',
        );
        expect(empty.dimension).toBeUndefined();
        expect(empty.sheetFormatPr).toBeUndefined();
        expect(empty.cols).toEqual([]);
        expect(empty.rows.size).toBe(0);
        expect(empty.mergeCells).toEqual([]);

        try {
            parseWorksheet(
                XmlDocument.parse(`<other xmlns="${SPREADSHEET_NS}"/>`),
                [],
                '/xl/worksheets/bad.xml',
            );
            expect.unreachable('expected INVALID_WORKSHEET');
        } catch (err) {
            expect(err).toBeInstanceOf(XlsxError);
            expect((err as XlsxError).code).toBe('INVALID_WORKSHEET');
        }
    });
});
