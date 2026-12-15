import { XmlDocument } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { parseCellRef } from '../../../src/common/cell-ref.js';
import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseSheetData } from '../../../src/features/worksheet/sheet-data.js';
import type { Cell, Row } from '../../../src/features/worksheet/sheet-data.js';

function cellByRef(rows: ReadonlyMap<number, Row>, ref: string): Cell | undefined {
    const parsed = parseCellRef(ref);
    return parsed !== undefined ? rows.get(parsed.row)?.cells.get(parsed.col) : undefined;
}

describe('features/worksheet/sheet-data', () => {
    it('parses all standard cell types (n, s, inlineStr, str, b, e, d) and styled empty cells', () => {
        const xml = `<sheetData xmlns="${SPREADSHEET_NS}">
    <row r="1">
        <c r="A1"><v>42.5</v></c>
        <c r="B1" t="b"><v>1</v></c>
        <c r="C1" t="b"><v>0</v></c>
        <c r="D1" t="s"><v>0</v></c>
        <c r="E1" s="1" t="s"><v>1</v></c>
        <c r="F1" t="e"><v>#DIV/0!</v></c>
        <c r="G1" t="inlineStr"><is><t>漢</t><rPh sb="0" eb="1"><t>カン</t></rPh></is></c>
        <c r="H1" s="2"/>
        <c r="I1" t="d"><v>2026-12-15</v></c>
    </row>
</sheetData>`;

        const rows = parseSheetData(
            XmlDocument.parse(xml).root,
            ['Hello', '#DIV/0!'],
            '/xl/worksheets/sheet1.xml',
        );

        expect(rows.get(1)?.cells.size).toBe(9);
        expect(cellByRef(rows, 'A1')).toMatchObject({
            ref: 'A1',
            row: 1,
            col: 1,
            value: 42.5,
            valueType: 'number',
            styleIndex: undefined,
        });
        expect(cellByRef(rows, 'B1')).toMatchObject({ value: true, valueType: 'boolean' });
        expect(cellByRef(rows, 'C1')).toMatchObject({ value: false, valueType: 'boolean' });
        expect(cellByRef(rows, 'D1')).toMatchObject({ value: 'Hello', valueType: 'string' });
        expect(cellByRef(rows, 'E1')).toMatchObject({
            value: '#DIV/0!',
            valueType: 'string',
            styleIndex: 1,
        });
        expect(cellByRef(rows, 'F1')).toMatchObject({ value: '#DIV/0!', valueType: 'error' });
        expect(cellByRef(rows, 'G1')).toMatchObject({ value: '漢', valueType: 'string' });
        expect(cellByRef(rows, 'H1')).toMatchObject({
            value: null,
            valueType: 'empty',
            styleIndex: 2,
        });
        expect(cellByRef(rows, 'I1')).toMatchObject({
            value: '2026-12-15',
            valueType: 'string',
        });
        expect(cellByRef(rows, 'I1')?.rawXml.attr('t')).toBe('d');
    });

    it('parses normal, shared master/slave, array formulas and distinguishes cached empty string vs uncached', () => {
        const xml = `<sheetData xmlns="${SPREADSHEET_NS}">
    <row r="1">
        <c r="B1"><f>SUM(A1:A4)</f><v>100</v></c>
        <c r="C1"><f t="shared" ref="C1:C2" si="0">A1*2</f><v>20</v></c>
        <c r="D1"><f t="array" ref="D1:D2">A1:A2+1</f><v>11</v></c>
    </row>
    <row r="2">
        <c r="B2" t="str"><f>IF(A1&gt;5,"OK","NO")</f><v>OK</v></c>
        <c r="C2"><f t="shared" si="0"/><v>40</v></c>
        <c r="D2"><v>21</v></c>
    </row>
    <row r="3">
        <c r="B3" t="str"><f>IF(A1&gt;5,"","NO")</f><v/></c>
        <c r="C3" t="str"><f>IF(A1&gt;5,"","NO")</f></c>
        <c r="D3"><f>A1+1</f></c>
    </row>
</sheetData>`;

        const rows = parseSheetData(XmlDocument.parse(xml).root, [], '/xl/worksheets/sheet1.xml');

        expect(cellByRef(rows, 'B1')?.formula).toMatchObject({
            kind: 'normal',
            text: 'SUM(A1:A4)',
            ref: undefined,
            sharedIndex: undefined,
            hasCachedValue: true,
        });
        expect(cellByRef(rows, 'C1')?.formula).toMatchObject({
            kind: 'shared',
            text: 'A1*2',
            ref: 'C1:C2',
            sharedIndex: 0,
            hasCachedValue: true,
        });
        expect(cellByRef(rows, 'C2')?.formula).toMatchObject({
            kind: 'shared',
            text: undefined,
            ref: undefined,
            sharedIndex: 0,
            hasCachedValue: true,
        });
        expect(cellByRef(rows, 'C2')?.value).toBe(40);
        expect(cellByRef(rows, 'D1')?.formula).toMatchObject({
            kind: 'array',
            text: 'A1:A2+1',
            ref: 'D1:D2',
            hasCachedValue: true,
        });
        expect(cellByRef(rows, 'D2')?.formula).toBeUndefined();
        expect(cellByRef(rows, 'D2')?.value).toBe(21);

        expect(cellByRef(rows, 'B2')).toMatchObject({ value: 'OK', valueType: 'string' });
        expect(cellByRef(rows, 'B2')?.formula?.hasCachedValue).toBe(true);
        expect(cellByRef(rows, 'B3')).toMatchObject({ value: '', valueType: 'string' });
        expect(cellByRef(rows, 'B3')?.formula?.hasCachedValue).toBe(true);
        expect(cellByRef(rows, 'C3')).toMatchObject({ value: null, valueType: 'empty' });
        expect(cellByRef(rows, 'C3')?.formula?.hasCachedValue).toBe(false);
        expect(cellByRef(rows, 'D3')).toMatchObject({ value: null, valueType: 'empty' });
        expect(cellByRef(rows, 'D3')?.formula?.hasCachedValue).toBe(false);
    });

    it('supports Strict SpreadsheetML and implicit row/cell coordinates', () => {
        const strictXml = `<x:sheetData xmlns:x="${SPREADSHEET_STRICT_NS}">
    <x:row>
        <x:c><x:v>1</x:v></x:c>
        <x:c><x:v>2</x:v></x:c>
    </x:row>
</x:sheetData>`;

        const rows = parseSheetData(
            XmlDocument.parse(strictXml).root,
            [],
            '/xl/worksheets/sheet1.xml',
        );
        expect(Array.from(rows.get(1)?.cells.values() ?? []).map((c) => [c.ref, c.value])).toEqual([
            ['A1', 1],
            ['B1', 2],
        ]);
    });

    it('parses row-level attributes including cell-less rows and ht without customHeight', () => {
        const xml = `<sheetData xmlns="${SPREADSHEET_NS}">
    <row r="1" spans="1:5" ht="36"><c r="A1"><v>1</v></c></row>
    <row r="2" ht="32" customHeight="1" hidden="1" thickTop="1" thickBot="1"/>
    <row r="4" s="3" customFormat="1" outlineLevel="2" collapsed="1"/>
</sheetData>`;

        const rows = parseSheetData(XmlDocument.parse(xml).root, [], '/xl/worksheets/sheet1.xml');

        expect(rows.size).toBe(3);
        expect(rows.get(1)).toMatchObject({
            row: 1,
            spans: '1:5',
            height: 36,
            customHeight: false,
            hidden: false,
        });
        expect(rows.get(1)?.cells.size).toBe(1);
        expect(rows.get(1)?.rawXml.name).toBe('row');

        expect(rows.get(2)).toMatchObject({
            row: 2,
            height: 32,
            customHeight: true,
            hidden: true,
            thickTop: true,
            thickBot: true,
        });
        expect(rows.get(2)?.cells.size).toBe(0);

        expect(rows.get(4)).toMatchObject({
            row: 4,
            styleIndex: 3,
            customFormat: true,
            outlineLevel: 2,
            collapsed: true,
        });
        expect(rows.get(4)?.cells.size).toBe(0);
    });

    it('handles unsorted columns and duplicate row/cell definitions (last-wins)', () => {
        const xml = `<sheetData xmlns="${SPREADSHEET_NS}">
    <row r="1">
        <c r="C1"><v>30</v></c>
        <c r="A1"><v>10</v></c>
        <c r="A1"><v>11</v></c>
    </row>
    <row r="1">
        <c r="B1"><v>20</v></c>
    </row>
</sheetData>`;

        const rows = parseSheetData(XmlDocument.parse(xml).root, [], '/xl/worksheets/sheet1.xml');
        expect(cellByRef(rows, 'A1')?.value).toBe(11);
        expect(cellByRef(rows, 'B1')?.value).toBe(20);
        expect(cellByRef(rows, 'C1')?.value).toBe(30);
        expect(cellByRef(rows, 'D1')).toBeUndefined();
    });

    it('throws typed XlsxError on invalid row/cell refs, indices, and values', () => {
        const expectCode = (xml: string, code: string, sst: string[] = []): void => {
            try {
                parseSheetData(XmlDocument.parse(xml).root, sst, '/xl/worksheets/sheet1.xml');
                expect.unreachable(`expected ${code}`);
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe(code);
            }
        };

        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="0"/></sheetData>`,
            'INVALID_CELL_REF',
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1" ht="-2"/></sheetData>`,
            'INVALID_WORKSHEET',
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1" hidden="invalid"/></sheetData>`,
            'INVALID_WORKSHEET',
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1"><c r="BAD"><v>1</v></c></row></sheetData>`,
            'INVALID_CELL_REF',
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>`,
            'INVALID_SHARED_STRING_INDEX',
            [],
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1"><c r="A1"><v>not-a-num</v></c></row></sheetData>`,
            'INVALID_CELL_VALUE',
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1"><c r="A1" t="b"><v>2</v></c></row></sheetData>`,
            'INVALID_CELL_VALUE',
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1"><c r="A1" s="-1"><v>1</v></c></row></sheetData>`,
            'INVALID_CELL_VALUE',
        );
        expectCode(
            `<sheetData xmlns="${SPREADSHEET_NS}"><row r="1"><c r="A1"><f t="weird">1+1</f></c></row></sheetData>`,
            'INVALID_CELL_VALUE',
        );
    });
});
