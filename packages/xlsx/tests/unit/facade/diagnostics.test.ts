import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';

import type { PartDiagnostic } from '../../../src/index.js';

const WB_DIAG: PartDiagnostic = {
    code: 'OUT_OF_ORDER_ELEMENT',
    path: '/xl/workbook.xml',
    message: 'Synthetic workbook diagnostic',
};

const STYLES_DIAG: PartDiagnostic = {
    code: 'INVALID_VALUE',
    element: 'color',
    attribute: 'rgb',
    path: '/xl/styles.xml',
    message: 'Synthetic styles diagnostic',
    rawValue: '000000',
};

const SHEET1_DIAG: PartDiagnostic = {
    code: 'INVALID_VALUE',
    element: 'autoFilter',
    attribute: 'ref',
    path: '/xl/worksheets/sheet1.xml',
    message: 'Synthetic worksheet diagnostic',
    rawValue: '$A$1:$B$2',
};

vi.mock('../../../src/parts/workbook/index.js', async (importOriginal) => {
    const actual = await importOriginal<typeof import('../../../src/parts/workbook/index.js')>();
    return {
        ...actual,
        parseWorkbookPart: (part: Parameters<typeof actual.parseWorkbookPart>[0]) => ({
            ...actual.parseWorkbookPart(part),
            diagnostics: [WB_DIAG],
        }),
    };
});

vi.mock('../../../src/parts/styles/index.js', async (importOriginal) => {
    const actual = await importOriginal<typeof import('../../../src/parts/styles/index.js')>();
    return {
        ...actual,
        parseStylesPart: (part: Parameters<typeof actual.parseStylesPart>[0]) => ({
            ...actual.parseStylesPart(part),
            diagnostics: [STYLES_DIAG],
        }),
    };
});

vi.mock('../../../src/parts/worksheet/index.js', async (importOriginal) => {
    const actual = await importOriginal<typeof import('../../../src/parts/worksheet/index.js')>();
    return {
        ...actual,
        parseWorksheetPartWithVariant: (
            part: Parameters<typeof actual.parseWorksheetPartWithVariant>[0],
        ) => {
            const parsed = actual.parseWorksheetPartWithVariant(part);
            return {
                ...parsed,
                worksheet: {
                    ...parsed.worksheet,
                    diagnostics: part.path === '/xl/worksheets/sheet1.xml' ? [SHEET1_DIAG] : [],
                },
            };
        },
    };
});

import { openWorkbook } from '../../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function makeWorkbookBytes(): Uint8Array {
    return zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
        ),
        '_rels/.rels': strToU8(
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        ),
        'xl/workbook.xml': strToU8(
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>`,
        ),
        'xl/_rels/workbook.xml.rels': strToU8(
            `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>
                <Relationship Id="rId3" Type="${OFFICE_REL_NS}/styles" Target="styles.xml"/>
            </Relationships>`,
        ),
        'xl/styles.xml': strToU8(`<styleSheet xmlns="${SPREADSHEET_NS}"/>`),
        'xl/worksheets/sheet1.xml': strToU8(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
        ),
        'xl/worksheets/sheet2.xml': strToU8(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
        ),
    });
}

describe('FWorkbook.diagnostics() end-to-end aggregation', () => {
    it('aggregates non-empty diagnostics from root and lazily loaded Parts in load order without duplicates', () => {
        const wb = openWorkbook(makeWorkbookBytes());

        // Only root workbook.xml is loaded on open
        expect(wb.parts.workbook.diagnostics).toEqual([WB_DIAG]);
        expect(wb.diagnostics()).toEqual([WB_DIAG]);

        // Load styles.xml lazily
        const styles = wb.parts.styles();
        expect(styles?.diagnostics).toEqual([STYLES_DIAG]);
        expect(wb.diagnostics()).toEqual([WB_DIAG, STYLES_DIAG]);

        // Load sheet1.xml lazily (sheet2.xml stays unvisited)
        const sheet1 = wb.worksheet('S1');
        expect(sheet1?.parts.worksheet.diagnostics).toEqual([SHEET1_DIAG]);
        expect(wb.diagnostics()).toEqual([WB_DIAG, STYLES_DIAG, SHEET1_DIAG]);

        // Re-accessing cached Parts must not duplicate diagnostics
        expect(wb.parts.styles()).toBe(styles);
        expect(wb.worksheetAt(0)?.parts.worksheet).toBe(sheet1?.parts.worksheet);
        expect(wb.diagnostics()).toEqual([WB_DIAG, STYLES_DIAG, SHEET1_DIAG]);
    });
});
