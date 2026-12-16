import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { Sheet, Workbook, XlsxError, openWorkbook } from '../../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function zipFiles(files: Record<string, string>): Uint8Array {
    const entries: Record<string, Uint8Array> = {};
    for (const [k, v] of Object.entries(files)) {
        entries[k] = strToU8(v);
    }
    return zipSync(entries);
}

describe('facade/workbook & sheet (synthetic unit tests)', () => {
    it('opens Strict OOXML workbooks, lazily loads sheets & sharedStrings, and exposes Part-level xmlDocument()', () => {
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
                    <sheet name="First" sheetId="10" r:id="rId1"/>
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
            'xl/sharedStrings.xml': `<sst xmlns="${SPREADSHEET_STRICT_NS}" count="1" uniqueCount="1"><si><t>StrictVal</t></si></sst>`,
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
        // WorkbookPart 忠实保留全部 3 条 <sheet>（含 ChartTab）
        expect(wb.part.sheets).toHaveLength(3);
        expect(wb.part.sheets[0]?.state).toBeUndefined();
        expect(wb.xmlDocument().root.name).toBe('workbook');

        const sstPart = wb.sharedStringsPart();
        expect(sstPart?.si).toEqual([{ t: 'StrictVal', r: [], rPh: [], phoneticPr: undefined }]);
        expect(sstPart?.xmlDocument().root.name).toBe('sst');
        expect(wb.sharedStrings()).toEqual(['StrictVal']);

        // chartsheet 被 Facade 过滤；访问 First 时流式解析并缓存 Sheet
        const first = wb.sheet('First');
        expect(first).toBeInstanceOf(Sheet);
        expect(first?.name).toBe('First');
        expect(first?.sheetId).toBe(10);
        expect(first?.state).toBe('visible');
        expect(first?.path).toBe('/xl/worksheets/alpha.xml');
        expect(first?.dimension?.ref).toBe('A1:B2');
        expect(first?.mergeCells.map((m) => m.ref)).toEqual(['A1:B2']);
        expect(first?.cell('a1')).toMatchObject({ ref: 'A1', t: 's', v: '0' });
        expect(first?.cellAt(1, 1)?.ref).toBe('A1');
        expect(first?.cellValue('A1')).toEqual({
            value: 'StrictVal',
            valueType: 'string',
            hasCachedValue: true,
        });
        expect(first?.cellValueAt(1, 1)?.value).toBe('StrictVal');
        expect(first?.cellAt(0, 1)).toBeUndefined();
        expect(first?.xmlDocument().root.name).toBe('worksheet');

        const visitedRefs: string[] = [];
        first?.forEachCell((c) => {
            visitedRefs.push(c.ref);
        });
        expect(visitedRefs).toEqual(['A1']);
        expect(wb.sheetAt(0)).toBe(first);
        expect(wb.sheet('ChartTab')).toBeUndefined();
        expect(wb.sheetAt(99)).toBeUndefined();

        // 访问 BrokenLazy 时立即触发流式解析并抛出底层 XmlError
        expect(() => wb.sheet('BrokenLazy')).toThrow();
        expect(() => wb.sheets()).toThrow();
    });

    it('lazily defers sharedStrings.xml parsing until requested and throws INVALID_SHARED_STRINGS when target missing', () => {
        const missingSst = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/sharedStrings" Target="missing-sst.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><v>7</v></c><c r="B1" t="s"/><c r="C1" t="s"><v/></c></row></sheetData></worksheet>`,
        });

        const wb = openWorkbook(missingSst);
        // 数值单元格与无索引的空 t="s" 单元格均不触碰 sharedStrings.xml
        expect(wb.sheet('S1')?.cellValue('A1')?.value).toBe(7);
        expect(wb.sheet('S1')?.cellValue('B1')).toEqual({
            value: null,
            valueType: 'empty',
            hasCachedValue: false,
        });
        expect(wb.sheet('S1')?.cellValue('C1')).toEqual({
            value: null,
            valueType: 'empty',
            hasCachedValue: false,
        });
        // 显式访问 sharedStringsPart() 时才报错
        expectErrorCode(() => wb.sharedStringsPart(), 'INVALID_SHARED_STRINGS');
        // 无 styles 关系时 stylesPart() 返回 undefined 并缓存
        expect(wb.stylesPart()).toBeUndefined();
        expect(wb.stylesPart()).toBeUndefined();
    });

    it('lazily loads styles.xml, caches result, and throws INVALID_STYLES when styles target is missing', () => {
        const withStyles = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheets/></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/styles" Target="styles.xml"/>
            </Relationships>`,
            'xl/styles.xml': `<styleSheet xmlns="${SPREADSHEET_STRICT_NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts></styleSheet>`,
        });
        const wb = openWorkbook(withStyles);
        const styles = wb.stylesPart();
        expect(styles?.path).toBe('/xl/styles.xml');
        expect(styles?.numFmts).toEqual([{ numFmtId: 164, formatCode: '0.00' }]);
        expect(wb.stylesPart()).toBe(styles);
        expect(styles?.xmlDocument().root.name).toBe('styleSheet');

        const missingStyles = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/styles" Target="missing-styles.xml"/>
            </Relationships>`,
        });
        const brokenWb = openWorkbook(missingStyles);
        // 两次调用都应抛错（失败不缓存）
        expectErrorCode(() => brokenWb.stylesPart(), 'INVALID_STYLES');
        expectErrorCode(() => brokenWb.stylesPart(), 'INVALID_STYLES');

        const multipleStyles = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/styles" Target="styles1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/styles" Target="styles2.xml"/>
            </Relationships>`,
            'xl/styles1.xml': `<styleSheet xmlns="${SPREADSHEET_NS}"/>`,
            'xl/styles2.xml': `<styleSheet xmlns="${SPREADSHEET_NS}"/>`,
        });
        expectErrorCode(() => openWorkbook(multipleStyles).stylesPart(), 'INVALID_STYLES');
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
