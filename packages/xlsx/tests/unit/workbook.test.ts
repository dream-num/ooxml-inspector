import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../src/common/namespace.js';
import { Sheet, Workbook, XlsxError, openWorkbook } from '../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function zipFiles(files: Record<string, string>): Uint8Array {
    const entries: Record<string, Uint8Array> = {};
    for (const [k, v] of Object.entries(files)) {
        entries[k] = strToU8(v);
    }
    return zipSync(entries);
}

describe('Workbook & Sheet (synthetic unit tests)', () => {
    it('opens Strict OOXML workbooks, skips chartsheets, and parses each sheet once on access', () => {
        const archive = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/custom-book.xml"/>
            </Relationships>`,
            'xl/custom-book.xml': `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                <workbookPr date1904="true"/>
                <sheets>
                    <sheet name="First" sheetId="10" state="visible" r:id="rId1"/>
                    <sheet name="ChartTab" sheetId="20" r:id="rId2"/>
                    <sheet name="BrokenLazy" sheetId="2" state="veryHidden" r:id="rId3"/>
                </sheets>
            </workbook>`,
            'xl/_rels/custom-book.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/worksheet" Target="worksheets/alpha.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_STRICT_NS}/chartsheet" Target="chartsheets/c1.xml"/>
                <Relationship Id="rId3" Type="${OFFICE_REL_STRICT_NS}/worksheet" Target="worksheets/broken.xml"/>
                <Relationship Id="rId4" Type="${OFFICE_REL_STRICT_NS}/sharedStrings" Target="sharedStrings.xml"/>
            </Relationships>`,
            'xl/sharedStrings.xml': `<sst xmlns="${SPREADSHEET_STRICT_NS}"><si><t>StrictVal</t></si></sst>`,
            'xl/worksheets/alpha.xml': `<worksheet xmlns="${SPREADSHEET_STRICT_NS}">
                <dimension ref="A1:B2"/>
                <sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>
                <mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>
            </worksheet>`,
            'xl/chartsheets/c1.xml': '<chartsheet/>',
            // 故意损坏第 2 张表 XML，验证未访问该表时 openWorkbook 与访问其他表均不受影响
            'xl/worksheets/broken.xml': '<worksheet><unclosed>',
        });

        const wb = openWorkbook(archive);
        expect(wb).toBeInstanceOf(Workbook);
        expect(wb.date1904).toBe(true);
        expect(wb.sharedStrings()).toEqual(['StrictVal']);

        // chartsheet 被过滤；访问 First 时一次性完成该表全部解析并缓存 Sheet 实例
        const first = wb.sheet('First');
        expect(first).toBeInstanceOf(Sheet);
        expect(first?.name).toBe('First');
        expect(first?.sheetId).toBe(10);
        expect(first?.state).toBe('visible');
        expect(first?.path).toBe('/xl/worksheets/alpha.xml');
        expect(first?.dimension?.ref).toBe('A1:B2');
        expect(first?.mergeCells.map((m) => m.ref)).toEqual(['A1:B2']);
        expect(first?.cell('a1')?.value).toBe('StrictVal');
        expect(first?.cellAt(1, 1)?.value).toBe('StrictVal');
        expect(first?.cellAt(0, 1)).toBeUndefined();
        const visitedRefs: string[] = [];
        first?.forEachCell((c) => {
            visitedRefs.push(c.ref);
        });
        expect(visitedRefs).toEqual(['A1']);
        expect(wb.sheetAt(0)).toBe(first);
        expect(wb.sheet('ChartTab')).toBeUndefined();
        expect(wb.sheetAt(99)).toBeUndefined();

        // 访问 BrokenLazy 时立即触发整表解析并抛出底层 XmlError
        expect(() => wb.sheet('BrokenLazy')).toThrow();
        expect(() => wb.sheets()).toThrow();
    });

    it('throws typed XlsxError on missing workbook, invalid workbook, and missing sheet parts', () => {
        const noWb = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        });
        expectErrorCode(() => openWorkbook(noWb), 'MISSING_WORKBOOK');

        const wrongRoot = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<notWorkbook xmlns="${SPREADSHEET_NS}"/>`,
        });
        expectErrorCode(() => openWorkbook(wrongRoot), 'INVALID_WORKBOOK');

        const missingSheetPart = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/missing.xml"/></Relationships>`,
        });
        expectErrorCode(() => openWorkbook(missingSheetPart), 'MISSING_SHEET_PART');
    });
});

function expectErrorCode(fn: () => void, code: string): void {
    try {
        fn();
        expect.unreachable(`expected ${code}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}
