import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseWorksheetPart } from '../../../src/parts/worksheet/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function makeWorksheetPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/worksheets/sheet1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/worksheets/sheet1.xml');
    if (part === undefined) {
        throw new Error('missing worksheet part');
    }
    return part;
}

describe('parts/worksheet (parseWorksheetPart)', () => {
    it('faithfully streams dimension, sheetFormatPr, multi-<cols>, rows, cells, formulas, merges, and lazy rawXml()', () => {
        const part = makeWorksheetPart(
            `<worksheet xmlns="${SPREADSHEET_STRICT_NS}">
                <dimension ref="a1:d5"/>
                <sheetFormatPr baseColWidth="10" defaultRowHeight="15" customHeight="1"/>
                <cols><col min="1" max="1" width="12.5" customWidth="1"/></cols>
                <cols><col min="2" max="4" style="3" hidden="1" outlineLevel="2"/></cols>
                <sheetData>
                    <row r="1" spans="1:4" ht="24" customHeight="1" s="1" customFormat="1" ph="1">
                        <c r="A1" s="2" cm="1" vm="3" ph="1"><v>42.5</v></c>
                        <c r="B1" t="s"><v>0</v></c>
                        <c r="C1" t="str"><f t="shared" ref="C1:C2" si="0" ca="1">A1*2</f><v/></c>
                        <c r="D1" t="inlineStr"><is><r><t>Hi </t></r><r><rPr><b/></rPr><t>World_x000D_</t></r><rPh sb="0" eb="2"><t>skip</t></rPh></is></c>
                    </row>
                    <row>
                        <c><f t="shared" si="0"/></c>
                        <c r="B2" t="n" s="4"/>
                    </row>
                    <row r="5" hidden="1"/>
                </sheetData>
                <mergeCells count="2">
                    <mergeCell ref="A1:B1"/>
                    <mergeCell ref="C3:D4"/>
                </mergeCells>
                <extLst><ext uri="{ignored}"><unknown/></ext></extLst>
            </worksheet>`,
        );

        const ws = parseWorksheetPart(part);
        expect(ws.path).toBe('/xl/worksheets/sheet1.xml');
        expect(ws.rawPart).toBe(part);

        expect(ws.dimension).toEqual({
            ref: 'A1:D5',
            startRow: 1,
            startCol: 1,
            endRow: 5,
            endCol: 4,
        });

        // 省略的可选属性忠实保留 undefined
        expect(ws.sheetFormatPr).toEqual({
            baseColWidth: 10,
            defaultColWidth: undefined,
            defaultRowHeight: 15,
            customHeight: true,
            zeroHeight: undefined,
            outlineLevelRow: undefined,
            outlineLevelCol: undefined,
            thickTop: undefined,
            thickBottom: undefined,
        });

        expect(ws.cols).toEqual([
            {
                min: 1,
                max: 1,
                width: 12.5,
                style: undefined,
                hidden: undefined,
                bestFit: undefined,
                customWidth: true,
                outlineLevel: undefined,
                collapsed: undefined,
                phonetic: undefined,
            },
            {
                min: 2,
                max: 4,
                width: undefined,
                style: 3,
                hidden: true,
                bestFit: undefined,
                customWidth: undefined,
                outlineLevel: 2,
                collapsed: undefined,
                phonetic: undefined,
            },
        ]);

        expect(Array.from(ws.rows.keys())).toEqual([1, 2, 5]);
        const r1 = ws.rows.get(1);
        expect(r1).toMatchObject({
            row: 1,
            spans: '1:4',
            s: 1,
            customFormat: true,
            ht: 24,
            customHeight: true,
            hidden: undefined,
            outlineLevel: undefined,
            collapsed: undefined,
            thickTop: undefined,
            thickBot: undefined,
            ph: true,
        });

        expect(r1?.cells.get(1)).toEqual({
            ref: 'A1',
            row: 1,
            col: 1,
            t: undefined,
            s: 2,
            cm: 1,
            vm: 3,
            ph: true,
            v: '42.5',
            is: undefined,
            f: undefined,
        });
        expect(r1?.cells.get(2)).toMatchObject({ ref: 'B1', t: 's', v: '0' });
        expect(r1?.cells.get(3)).toEqual({
            ref: 'C1',
            row: 1,
            col: 3,
            t: 'str',
            s: undefined,
            cm: undefined,
            vm: undefined,
            ph: undefined,
            v: '',
            is: undefined,
            f: {
                t: 'shared',
                ref: 'C1:C2',
                si: 0,
                aca: undefined,
                ca: true,
                dt2D: undefined,
                dtr: undefined,
                del1: undefined,
                del2: undefined,
                r1: undefined,
                r2: undefined,
                text: 'A1*2',
            },
        });
        expect(r1?.cells.get(4)).toMatchObject({
            ref: 'D1',
            t: 'inlineStr',
            v: undefined,
            is: 'Hi World\r',
        });

        // 省略 row/@r 与 c/@r 时按顺序递增；无 <v> 时 v 为 undefined
        const r2 = ws.rows.get(2);
        expect(r2?.cells.get(1)).toMatchObject({
            ref: 'A2',
            row: 2,
            col: 1,
            v: undefined,
            f: { t: 'shared', si: 0, text: undefined },
        });
        expect(r2?.cells.get(2)).toMatchObject({ ref: 'B2', t: 'n', s: 4, v: undefined });

        const r5 = ws.rows.get(5);
        expect(r5?.hidden).toBe(true);
        expect(r5?.cells.size).toBe(0);

        expect(ws.mergeCells).toEqual([
            { ref: 'A1:B1', startRow: 1, startCol: 1, endRow: 1, endCol: 2 },
            { ref: 'C3:D4', startRow: 3, startCol: 3, endRow: 4, endCol: 4 },
        ]);

        const raw = ws.rawXml();
        expect(raw.root.name).toBe('worksheet');
        expect(ws.rawXml()).toBe(raw);
    });

    it('rejects malformed elements, duplicate singletons, and invalid attribute types', () => {
        expectError(`<notWorksheet xmlns="${SPREADSHEET_NS}"/>`, 'INVALID_WORKSHEET');
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dimension ref="A1"/><dimension ref="B2"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr defaultRowHeight="15"/><sheetFormatPr defaultRowHeight="16"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/><sheetData/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><mergeCells/><mergeCells/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dimension ref="C5:A1"/></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><mergeCells><mergeCell ref="bad"/></mergeCells></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr defaultRowHeight="0x10"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><cols><col min="3" max="2"/></cols></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1" t="unknown"/></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><v>1</v><v>2</v></c></row></sheetData></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f t="bad">1</f></c></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A2"><v>1</v></c></row></sheetData></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f t="array" ref="B5:A1">1</f></c></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f t="dataTable" r1="bad">1</f></c></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr defaultRowHeight="15" outlineLevelRow="8"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><cols><col min="1" max="1" outlineLevel="8"/></cols></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1" outlineLevel="8"/></sheetData></worksheet>`,
            'INVALID_WORKSHEET',
        );
    });
});

function expectError(xml: string, code: string): void {
    try {
        parseWorksheetPart(makeWorksheetPart(xml));
        expect.unreachable(`expected ${code} for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}
