import { XmlDocument } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseDimension } from '../../../src/features/worksheet/dimension.js';

describe('features/worksheet/dimension', () => {
    it('parses single-cell, range, and lowercase <dimension> refs while preserving rawXml', () => {
        const rangeDoc = XmlDocument.parse(`<dimension xmlns="${SPREADSHEET_NS}" ref="a1:d5"/>`);
        const rangeDim = parseDimension(rangeDoc.root, '/xl/worksheets/sheet1.xml');
        expect(rangeDim).toMatchObject({
            ref: 'A1:D5',
            startRow: 1,
            startCol: 1,
            endRow: 5,
            endCol: 4,
        });
        expect(rangeDim.rawXml.name).toBe('dimension');
        expect(rangeDim.rawXml.attr('ref')).toBe('a1:d5');

        const singleDoc = XmlDocument.parse(`<dimension xmlns="${SPREADSHEET_NS}" ref="C4"/>`);
        expect(parseDimension(singleDoc.root, '/xl/worksheets/sheet1.xml')).toMatchObject({
            ref: 'C4',
            startRow: 4,
            startCol: 3,
            endRow: 4,
            endCol: 3,
        });
    });

    it('throws INVALID_CELL_REF on missing, malformed, or inverted <dimension ref>', () => {
        for (const xml of [
            `<dimension xmlns="${SPREADSHEET_NS}"/>`,
            `<dimension xmlns="${SPREADSHEET_NS}" ref="1:5"/>`,
            `<dimension xmlns="${SPREADSHEET_NS}" ref="C5:A1"/>`,
        ]) {
            try {
                parseDimension(XmlDocument.parse(xml).root, '/xl/worksheets/sheet1.xml');
                expect.unreachable('expected INVALID_CELL_REF');
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_CELL_REF');
            }
        }
    });
});
