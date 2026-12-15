import { XmlDocument } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseSheetFormatPr } from '../../../src/features/worksheet/sheet-format-pr.js';

describe('features/worksheet/sheet-format-pr', () => {
    it('parses minimal and full <sheetFormatPr> attributes with spec defaults', () => {
        const minimal = parseSheetFormatPr(
            XmlDocument.parse(`<sheetFormatPr xmlns="${SPREADSHEET_NS}" defaultRowHeight="16"/>`)
                .root,
            '/xl/worksheets/sheet1.xml',
        );
        expect(minimal).toMatchObject({
            baseColWidth: undefined,
            defaultColWidth: undefined,
            defaultRowHeight: 16,
            customHeight: false,
            zeroHeight: false,
            outlineLevelRow: 0,
            outlineLevelCol: 0,
            thickTop: false,
            thickBottom: false,
        });
        expect(minimal.rawXml.name).toBe('sheetFormatPr');

        const full = parseSheetFormatPr(
            XmlDocument.parse(
                `<sheetFormatPr xmlns="${SPREADSHEET_NS}" baseColWidth="10" defaultColWidth="15.5" defaultRowHeight="24" customHeight="1" zeroHeight="true" outlineLevelRow="2" outlineLevelCol="3" thickTop="1" thickBottom="1"/>`,
            ).root,
            '/xl/worksheets/sheet1.xml',
        );
        expect(full).toMatchObject({
            baseColWidth: 10,
            defaultColWidth: 15.5,
            defaultRowHeight: 24,
            customHeight: true,
            zeroHeight: true,
            outlineLevelRow: 2,
            outlineLevelCol: 3,
            thickTop: true,
            thickBottom: true,
        });
    });

    it('throws INVALID_WORKSHEET on missing defaultRowHeight or invalid attribute values', () => {
        for (const xml of [
            `<sheetFormatPr xmlns="${SPREADSHEET_NS}" baseColWidth="10"/>`,
            `<sheetFormatPr xmlns="${SPREADSHEET_NS}" defaultRowHeight="-1"/>`,
            `<sheetFormatPr xmlns="${SPREADSHEET_NS}" defaultRowHeight="16" customHeight="yes"/>`,
            `<sheetFormatPr xmlns="${SPREADSHEET_NS}" defaultRowHeight="16" outlineLevelRow="300"/>`,
        ]) {
            try {
                parseSheetFormatPr(XmlDocument.parse(xml).root, '/xl/worksheets/sheet1.xml');
                expect.unreachable('expected INVALID_WORKSHEET');
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_WORKSHEET');
            }
        }
    });
});
