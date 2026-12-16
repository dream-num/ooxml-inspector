import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseWorkbookPart } from '../../../src/parts/workbook/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function makePart(path: string, xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        [path.slice(1)]: strToU8(xml),
    });
    const part = openPackage(archive).part(path);
    if (part === undefined) {
        throw new Error(`missing part ${path}`);
    }
    return part;
}

describe('parts/workbook (parseWorkbookPart)', () => {
    it('faithfully parses workbookPr, all <sheet> refs (incl. omitted state), and lazy xmlDocument()', () => {
        const part = makePart(
            '/xl/workbook.xml',
            `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                <workbookPr date1904="true" codeName="ThisWorkbook" defaultThemeVersion="202300"/>
                <bookViews>
                    <workbookView xWindow="-100" yWindow="200" windowWidth="24000" windowHeight="18000" activeTab="1" visibility="visible" showSheetTabs="1"/>
                </bookViews>
                <sheets>
                    <sheet name="Data_x005F_x0041_" sheetId="01" r:id="rId1"/>
                    <sheet name="Hidden" sheetId=" +2 " state="hidden" r:id="rId2"/>
                    <sheet name="ChartTab" sheetId="9" state="visible" r:id="rId3"/>
                </sheets>
                <definedNames>
                    <definedName name="Sales_x0020_Total" comment="Sum_x0020_col" localSheetId="0" hidden="1" function="0" vbProcedure="1" xlm="0" functionGroupId="14" shortcutKey="k" publishToServer="1" workbookParameter="0">Data!$A$2:$A$3</definedName>
                    <definedName name="EmptyName"/>
                </definedNames>
                <calcPr calcId="191029" calcMode="manual" fullCalcOnLoad="1" refMode="R1C1" iterate="1" iterateCount="50" iterateDelta="0.0001"/>
            </workbook>`,
        );

        const parsed = parseWorkbookPart(part);
        expect(parsed.path).toBe('/xl/workbook.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed.workbookPr).toEqual({
            date1904: true,
            codeName: 'ThisWorkbook',
            defaultThemeVersion: 202300,
        });
        expect(parsed.bookViews).toEqual([
            {
                visibility: 'visible',
                minimized: undefined,
                showHorizontalScroll: undefined,
                showVerticalScroll: undefined,
                showSheetTabs: true,
                xWindow: -100,
                yWindow: 200,
                windowWidth: 24000,
                windowHeight: 18000,
                tabRatio: undefined,
                firstSheet: undefined,
                activeTab: 1,
                autoFilterDateGrouping: undefined,
            },
        ]);
        expect(parsed.calcPr).toEqual({
            calcId: 191029,
            calcMode: 'manual',
            fullCalcOnLoad: true,
            refMode: 'R1C1',
            iterate: true,
            iterateCount: 50,
            iterateDelta: 0.0001,
            fullPrecision: undefined,
            calcCompleted: undefined,
            calcOnSave: undefined,
            concurrentCalc: undefined,
            concurrentManualCount: undefined,
            forceFullCalc: undefined,
        });
        expect(parsed.sheets).toEqual([
            { name: 'Data_x0041_', sheetId: 1, state: undefined, rId: 'rId1' },
            { name: 'Hidden', sheetId: 2, state: 'hidden', rId: 'rId2' },
            { name: 'ChartTab', sheetId: 9, state: 'visible', rId: 'rId3' },
        ]);
        expect(parsed.definedNames).toEqual([
            {
                name: 'Sales Total',
                text: 'Data!$A$2:$A$3',
                comment: 'Sum col',
                customMenu: undefined,
                description: undefined,
                help: undefined,
                statusBar: undefined,
                localSheetId: 0,
                hidden: true,
                function: false,
                vbProcedure: true,
                xlm: false,
                functionGroupId: 14,
                shortcutKey: 'k',
                publishToServer: true,
                workbookParameter: false,
            },
            {
                name: 'EmptyName',
                text: '',
                comment: undefined,
                customMenu: undefined,
                description: undefined,
                help: undefined,
                statusBar: undefined,
                localSheetId: undefined,
                hidden: undefined,
                function: undefined,
                vbProcedure: undefined,
                xlm: undefined,
                functionGroupId: undefined,
                shortcutKey: undefined,
                publishToServer: undefined,
                workbookParameter: undefined,
            },
        ]);

        const raw = parsed.xmlDocument();
        expect(raw.root.name).toBe('workbook');
        expect(parsed.xmlDocument()).toBe(raw);
    });

    it('handles omitted workbookPr/sheets and rejects invalid root or attributes', () => {
        const minimal = parseWorkbookPart(
            makePart('/xl/workbook.xml', `<workbook xmlns="${SPREADSHEET_NS}"/>`),
        );
        expect(minimal.workbookPr).toBeUndefined();
        expect(minimal.bookViews).toEqual([]);
        expect(minimal.sheets).toEqual([]);
        expect(minimal.definedNames).toEqual([]);
        expect(minimal.calcPr).toBeUndefined();

        const badCases = [
            `<notWorkbook xmlns="${SPREADSHEET_NS}"/>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr date1904="yes"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr defaultThemeVersion="4294967296"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="0" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="4294967296" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" state="bad" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr/><workbookPr/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets><sheets/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames/><definedNames/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames><definedName>1</definedName></definedNames></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames><definedName name="X" localSheetId="-1">1</definedName></definedNames></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames><definedName name="X" hidden="yes">1</definedName></definedNames></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><bookViews/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><bookViews><workbookView visibility="bad"/></bookViews></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><calcPr/><calcPr/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><calcPr calcMode="bad"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><calcPr refMode="bad"/></workbook>`,
        ];

        for (const xml of badCases) {
            try {
                parseWorkbookPart(makePart('/xl/workbook.xml', xml));
                expect.unreachable(`expected INVALID_WORKBOOK for ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_WORKBOOK');
            }
        }
    });
});
