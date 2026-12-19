import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { XlsxError, openWorkbook } from '../../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function zipFiles(entries: Record<string, string>): Uint8Array {
    return zipSync(Object.fromEntries(Object.entries(entries).map(([k, v]) => [k, strToU8(v)])));
}

describe('第三方 XLSX 非标兼容与 PartDiagnostic（#179 / #177 #2）', () => {
    it('放行 <autoFilter ref> 中的绝对引用 $ 标记并保留原文与 ABSOLUTE_CELL_REF 诊断', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/><autoFilter ref="$A$1:$H$1517"/></worksheet>`,
        });

        const wb = openWorkbook(bytes);
        const ws = wb.worksheetAt(0);
        expect(ws?.parts.worksheet.autoFilter?.ref).toBe('$A$1:$H$1517');
        expect(ws?.parts.worksheet.diagnostics).toEqual([
            expect.objectContaining({
                code: 'ABSOLUTE_CELL_REF',
                path: '/xl/worksheets/sheet1.xml',
                rawValue: '$A$1:$H$1517',
            }),
        ]);
        expect(wb.diagnostics()).toEqual(ws?.parts.worksheet.diagnostics);
    });

    it('放行 PivotTable <location ref> 中的绝对引用 $ 标记并保留原文与 ABSOLUTE_CELL_REF 诊断', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
            'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`,
            'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="PivotTable1" cacheId="0" dataCaption="Values"><location ref="$A$3:$I$9" firstHeaderRow="1" firstDataRow="3" firstDataCol="1"/></pivotTableDefinition>`,
        });

        const wb = openWorkbook(bytes);
        const pt = wb.worksheetAt(0)?.parts.pivotTables()[0];
        expect(pt?.location.ref).toBe('$A$3:$I$9');
        expect(pt?.diagnostics).toEqual([
            expect.objectContaining({
                code: 'ABSOLUTE_CELL_REF',
                path: '/xl/pivotTables/pivotTable1.xml',
                rawValue: '$A$3:$I$9',
            }),
        ]);
        expect(wb.diagnostics()).toEqual(pt?.diagnostics);
    });

    it('仍拒绝 <autoFilter ref> 与 PivotTable <location ref> 中的非法 $ 写法、倒置与前导零行号', () => {
        for (const badRef of ['$$A$1:$B$2', '$A$5:$A$1', '$A:$B', '$A$1$:$B$2', '$A$0:$B$2']) {
            const wsBytes = zipFiles({
                '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
                'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
                'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/><autoFilter ref="${badRef}"/></worksheet>`,
            });
            expect(() => openWorkbook(wsBytes).worksheetAt(0)).toThrowError(XlsxError);

            const ptBytes = zipFiles({
                '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
                'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
                'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`,
                'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="PT" cacheId="0" dataCaption="V"><location ref="${badRef}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/></pivotTableDefinition>`,
            });
            expect(() => openWorkbook(ptBytes).worksheetAt(0)?.parts.pivotTables()).toThrowError(
                XlsxError,
            );
        }
    });

    it('放行 xl/styles.xml 中的 6 位 hex rgb，保留原文、记录 SHORT_HEX_RGB 并由 Facade 正确解析 6 位 RRGGBB', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/styles" Target="styles.xml"/>
            </Relationships>`,
            'xl/styles.xml': `<styleSheet xmlns="${SPREADSHEET_NS}">
                <fonts count="2">
                    <font><color rgb="000000"/></font>
                    <font><color indexed="0"/></font>
                </fonts>
                <fills count="1">
                    <fill><patternFill patternType="solid"><fgColor rgb="c4c4c4"/></patternFill></fill>
                </fills>
                <borders count="1"><border><left style="thin"><color rgb="FFFFFF"/></left></border></borders>
                <cellXfs count="2">
                    <xf fontId="0" fillId="0" borderId="0" applyFont="1" applyFill="1" applyBorder="1"/>
                    <xf fontId="1" fillId="0" borderId="0" applyFont="1"/>
                </cellXfs>
                <colors><indexedColors><rgbColor rgb="123456"/></indexedColors></colors>
            </styleSheet>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1" s="0"/><c r="B1" s="1"/></row></sheetData></worksheet>`,
        });

        const wb = openWorkbook(bytes);
        const styles = wb.parts.styles();
        expect(styles?.fonts[0]?.color?.rgb).toBe('000000');
        expect(styles?.fills[0]?.patternFill?.fgColor?.rgb).toBe('c4c4c4');
        expect(styles?.borders[0]?.left?.color?.rgb).toBe('FFFFFF');
        expect(styles?.colors?.indexedColors[0]?.rgb).toBe('123456');
        expect(styles?.diagnostics.map((d) => [d.code, d.rawValue])).toEqual([
            ['SHORT_HEX_RGB', '000000'],
            ['SHORT_HEX_RGB', 'c4c4c4'],
            ['SHORT_HEX_RGB', 'FFFFFF'],
            ['SHORT_HEX_RGB', '123456'],
        ]);

        // Facade resolves 6-digit RGB directly without stripping leading 2 chars
        const ws = wb.worksheetAt(0);
        const styleA1 = ws?.cell('A1')?.style();
        expect(styleA1?.font?.color?.rgb).toBe('000000');
        expect(styleA1?.fill?.fgColor?.rgb).toBe('C4C4C4');
        expect(styleA1?.border?.left?.color?.rgb).toBe('FFFFFF');
        expect(ws?.cell('B1')?.style()?.font?.color?.rgb).toBe('123456');
        expect(wb.diagnostics()).toEqual(styles?.diagnostics);
    });
});
